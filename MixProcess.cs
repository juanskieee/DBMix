using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using System.IO.Ports;
using System.Xml.Serialization;
using System.Diagnostics;
using System.Threading;

namespace DB_MixPage
{
    public partial class MixProcess : Form
    {
        Globalcass g;
        data data;
        public int qrLoopCount;
        public int qrLoopCountp2;
        public int counter = 0;
        public int counterp2 = 0;
        public string QRScan;
        public string QRCode;
        public string IDMAT;
        public string IDMATp2;
        public string ScanInput;
        public string[] QRArr = new string[30];
        public int Quantity = 1;
        public string Location = "H3Preform"; //"?H3 WIre";
        public string MixingIn = "Mixing In";
        public string MixingOut = "Mixing Out";
        public int countdown = 30;
        public int countdownp2 = 30;
        private DateTime? manualFinish1;
        private DateTime? manualFinish2;
        public MixProcess()
        {
            InitializeComponent();
            ///////////////////////////////////////////เปิดด้วย
         
            ConPortChk();
            ConPortChk2();
        }

        private bool IsPortDisabled(string portName)
        {
            return string.Equals(portName, "DISABLE", StringComparison.OrdinalIgnoreCase);
        }

        // Manual operation tracks actual independently operated mixing, not production transactions.
        private void StartManualMix(bool second)
        {
            string duration = second ? data.totalp2 : data.total;
            string operatorNo = second ? lab_OpNop2.Text : lab_OpNo.Text;
            int lots = second ? qrLoopCountp2 : qrLoopCount;
            TextBox startTime = second ? txt_starttimemixp2 : txt_starttimemix;
            if (lots < 1 || string.IsNullOrWhiteSpace(operatorNo) ||
                (duration != "15" && duration != "60") || startTime.Text != "")
            {
                MessageBox.Show("Validate the material and operator and resolve any existing mix first.");
                return;
            }

            if (MessageBox.Show("Confirm that an approved independent mixer is physically running at the required setting. This timer is local only; no production mixing record will be saved.",
                "Manual mixing", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }

            DateTime start = DateTime.Now;
            DateTime finish = start.AddMinutes(int.Parse(duration));
            ProgressBar progress = second ? progressBar2 : ProgressBar1;
            progress.Value = 0;
            progress.Maximum = int.Parse(duration) * 60;
            startTime.Text = start.ToString();
            (second ? txt_finishtimemixp2 : txt_finishtimemix).Text = finish.ToString();
            (second ? lbcomportChk2 : lbcomportChk).Text = "Manual - USB off";
            (second ? pic_StartMixp2 : pic_StartMix).Enabled = false;
            (second ? pic_EndMixp2 : pic_EndMix).Enabled = false;
            (second ? txt_QRinputp2 : txt_QRinput).Enabled = false;
            (second ? txt_OPinputp2 : txt_OPinput).Enabled = false;
            (second ? btn_clearallp2 : btn_clearall).Enabled = false;

            if (second)
            {
                manualFinish2 = finish;
                g.SaveLog2("MANUAL START - operator confirmed independent mixer; local only [" + operatorNo + "]");
                timer2.Start();
            }
            else
            {
                manualFinish1 = finish;
                g.SaveLog("MANUAL START - operator confirmed independent mixer; local only [" + operatorNo + "]");
                timer1.Start();
            }
            UpdateManualMixTimer(second);
        }

        // Use elapsed wall-clock time; the countdown cannot verify actual mixer operation.
        private void UpdateManualMixTimer(bool second)
        {
            DateTime? finish = second ? manualFinish2 : manualFinish1;
            if (!finish.HasValue) return;

            ProgressBar progress = second ? progressBar2 : ProgressBar1;
            int remaining = Math.Max(0, (int)Math.Ceiling((finish.Value - DateTime.Now).TotalSeconds));
            progress.Value = Math.Max(0, progress.Maximum - Math.Min(progress.Maximum, remaining));
            (second ? lab_coutdownp2 : lab_coutdown).Text = (remaining / 60).ToString("00") + ":" + (remaining % 60).ToString("00");

            if (remaining == 0)
            {
                (second ? timer2 : timer1).Stop();
                (second ? lbcomportChk2 : lbcomportChk).Text = "Manual - verify";
                (second ? pic_EndMixp2 : pic_EndMix).Enabled = true;
                (second ? pic_EndMixp2 : pic_EndMix).Image = Properties.Resources.EndRed;
            }
        }

        private void EndManualMix(bool second)
        {
            DateTime? finish = second ? manualFinish2 : manualFinish1;
            if (!finish.HasValue || DateTime.Now < finish.Value)
            {
                MessageBox.Show("No completed manual timer is available.");
                return;
            }

            // A timer alone is not evidence that paste was physically mixed.
            if (MessageBox.Show("Confirm the paste was physically mixed for the required duration and verified under the approved manual procedure. No production record will be saved.",
                "Manual mixing verification", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }

            if (second)
            {
                g.SaveLog2("MANUAL END - operator confirmed physical mixing; local only [" + lab_OpNop2.Text + "]");
                manualFinish2 = null;
                clearAllp2();
                lbcomportChk2.Text = "Port2 Disabled";
            }
            else
            {
                g.SaveLog("MANUAL END - operator confirmed physical mixing; local only [" + lab_OpNo.Text + "]");
                manualFinish1 = null;
                clearAll();
                lbcomportChk.Text = "Port1 Disabled";
            }
            (second ? txt_QRinputp2 : txt_QRinput).Enabled = true;
            (second ? txt_OPinputp2 : txt_OPinput).Enabled = true;
            (second ? txt_QRinputp2 : txt_QRinput).Focus();
        }

        private void WriteSerialPort(SerialPort serialPort, string portName, params string[] values)
        {
            if (IsPortDisabled(portName) || !serialPort.IsOpen)
            {
                return;
            }

            foreach (string value in values)
            {
                serialPort.Write(value);
            }
        }

        private void MixProcess_Load(object sender, EventArgs e)
        {
            g = new Globalcass();
            data = new data();

            clearAll();
            clearAllp2();
            CheckNetworkStatus();

            txt_QRinput.Focus();
            pic_StartMix.Enabled = false;
            pic_EndMix.Enabled = false;
            pic_StartMixp2.Enabled = false;
            pic_EndMixp2.Enabled = false;

            lab_ver.Text = "   Versions. " + Application.ProductVersion + System.Environment.NewLine + "Update : 01-Aug-2023";
            g.SaveLog(Properties.Settings.Default.MCNo + " ***** PROGRAM STARTED *****");
            g.SaveLog2(Properties.Settings.Default.MCNop2 + " ***** PROGRAM STARTED *****");
            switch (loadState())
            {
                case 0:
                    if (data.FinishTime <= data.timenow)
                    {
                        data.dirPath = Properties.Settings.Default.DataPath;
                        pic_StartMix.Image = Properties.Resources.StartGreen;
                        txt_starttimemix.BackColor = Color.PaleGreen;
                        txt_QRinput.Select();
                        pic_EndMix.Enabled = true;
                        pic_EndMix.Image = Properties.Resources.EndRed;
                        pic_StartMix.Image = Properties.Resources.StartGray;
                        timer1.Stop();
                        lab_coutdown.Text = "00:00";
                        WriteSerialPort(serialPort1, Properties.Settings.Default.USBPort1, "6", "5", "2");
                    }
                    else { 
                        timer1.Start();
                        ProgressBar1.Value = Math.Min(ProgressBar1.Maximum, Math.Max(ProgressBar1.Minimum , (int)(DateTime.Now - data.StartTime).TotalSeconds));
                    }

                    break;
                case 2:
                    if (data.FinishTimep2 <= data.timenow)
                    {
                        data.dirPath = Properties.Settings.Default.DataPath;
                        pic_StartMixp2.Image = Properties.Resources.StartGreen;
                        txt_starttimemixp2.BackColor = Color.PaleGreen;
                        txt_QRinputp2.Select();
                        pic_EndMixp2.Enabled = true;
                        pic_EndMixp2.Image = Properties.Resources.EndRed;
                        pic_StartMixp2.Image = Properties.Resources.StartGray;
                        timer2.Stop();
                        lab_coutdownp2.Text = "00:00";
                        WriteSerialPort(serialPort2, Properties.Settings.Default.USBPort2, "6", "5", "2");
                    }
                    else
                    {
                        timer2.Start();
                        progressBar2.Value = Math.Min(progressBar2.Maximum, Math.Max(progressBar2.Minimum, (int)(DateTime.Now - data.StartTimep2).TotalSeconds));
                    }
                    break;
                case -1:
                    g.SaveLog(Properties.Settings.Default.MCNo + " Flow Check ERROR");
                    this.Close();
                    break;
            }
        }

        private int loadState()
        {
            if (File.Exists(g.PathState + Properties.Settings.Default.MCNo + ".xml"))
            {
                ReadXML(g.PathState + Properties.Settings.Default.MCNo + ".xml", data);
                lab_Totallotinput.Text = data.qrLoopCount.ToString();
                lab_OpNo.Text = data.opidinput;
                txt_starttimemix.Text = data.StartTime.ToString();
                txt_finishtimemix.Text = data.FinishTime.ToString();
                data.timenow = DateTime.Now;
                if (data.total == "15")
                {
                    ProgressBar1.Value = data.progressbar / 9;
                    if (data.FinishTime < data.timenow)
                    {
                        pic_StartMix.Image = Properties.Resources.StartGray;
                        pic_EndMix.Enabled = true;
                        pic_EndMix.Image = Properties.Resources.EndRed;
                        ProgressBar1.Value = 900;
                    }
                    // add for timer checking
                    else 
                    {
                       //TimeSpan countdown = data.FinishTime - DateTime.Now;
                       // lab_coutdown = countdown.
                    }

                }
                else
                {
                    ProgressBar1.Value = data.progressbar / 36;
                    if (data.FinishTime < data.timenow)
                    {
                        pic_StartMix.Image = Properties.Resources.StartGray;
                        pic_EndMix.Enabled = true;
                        pic_EndMix.Image = Properties.Resources.EndRed;
                        ProgressBar1.Value = 100;
                    }
                }

                lab_Date1.Text = data.date1;
                lab_Date2.Text = data.date2;
                lab_Date3.Text = data.date3;
                lab_Date4.Text = data.date4;
                lab_Date5.Text = data.date5;
                lab_Date6.Text = data.date6;
                lab_Date7.Text = data.date7;
                lab_Date8.Text = data.date8;
                lab_Date9.Text = data.date9;
                lab_Date10.Text = data.date10;
                lab_Date11.Text = data.date11;
                lab_Date12.Text = data.date12;
                lab_Date13.Text = data.date13;
                lab_Date14.Text = data.date14;
                lab_Date15.Text = data.date15;
                lab_Date16.Text = data.date16;
                lab_Date17.Text = data.date17;
                lab_Date18.Text = data.date18;
                lab_Date19.Text = data.date19;
                lab_Date20.Text = data.date20;
                lab_Date21.Text = data.date21;
                lab_Date22.Text = data.date22;
                lab_Date23.Text = data.date23;
                lab_Date24.Text = data.date24;
                lab_Date25.Text = data.date25;
                lab_Date26.Text = data.date26;
                lab_Date27.Text = data.date27;
                lab_Date28.Text = data.date28;
                lab_Date29.Text = data.date29;
                lab_Date30.Text = data.date30;

                lab_AGPasteType1.Text = data.AGPasteType1;
                lab_AGPasteType2.Text = data.AGPasteType2;
                lab_AGPasteType3.Text = data.AGPasteType3;
                lab_AGPasteType4.Text = data.AGPasteType4;
                lab_AGPasteType5.Text = data.AGPasteType5;
                lab_AGPasteType6.Text = data.AGPasteType6;
                lab_AGPasteType7.Text = data.AGPasteType7;
                lab_AGPasteType8.Text = data.AGPasteType8;
                lab_AGPasteType9.Text = data.AGPasteType9;
                lab_AGPasteType10.Text = data.AGPasteType10;
                lab_AGPasteType11.Text = data.AGPasteType11;
                lab_AGPasteType12.Text = data.AGPasteType12;
                lab_AGPasteType13.Text = data.AGPasteType13;
                lab_AGPasteType14.Text = data.AGPasteType14;
                lab_AGPasteType15.Text = data.AGPasteType15;
                lab_AGPasteType16.Text = data.AGPasteType16;
                lab_AGPasteType17.Text = data.AGPasteType17;
                lab_AGPasteType18.Text = data.AGPasteType18;
                lab_AGPasteType19.Text = data.AGPasteType19;
                lab_AGPasteType20.Text = data.AGPasteType20;
                lab_AGPasteType21.Text = data.AGPasteType21;
                lab_AGPasteType22.Text = data.AGPasteType22;
                lab_AGPasteType23.Text = data.AGPasteType23;
                lab_AGPasteType24.Text = data.AGPasteType24;
                lab_AGPasteType25.Text = data.AGPasteType25;
                lab_AGPasteType26.Text = data.AGPasteType26;
                lab_AGPasteType27.Text = data.AGPasteType27;
                lab_AGPasteType28.Text = data.AGPasteType28;
                lab_AGPasteType29.Text = data.AGPasteType29;
                lab_AGPasteType30.Text = data.AGPasteType30;

                lab_AGLotNo1.Text = data.AGLotNo1;
                lab_AGLotNo2.Text = data.AGLotNo2;
                lab_AGLotNo3.Text = data.AGLotNo3;
                lab_AGLotNo4.Text = data.AGLotNo4;
                lab_AGLotNo5.Text = data.AGLotNo5;
                lab_AGLotNo6.Text = data.AGLotNo6;
                lab_AGLotNo7.Text = data.AGLotNo7;
                lab_AGLotNo8.Text = data.AGLotNo8;
                lab_AGLotNo9.Text = data.AGLotNo9;
                lab_AGLotNo10.Text = data.AGLotNo10;
                lab_AGLotNo11.Text = data.AGLotNo11;
                lab_AGLotNo12.Text = data.AGLotNo12;
                lab_AGLotNo13.Text = data.AGLotNo13;
                lab_AGLotNo14.Text = data.AGLotNo14;
                lab_AGLotNo15.Text = data.AGLotNo15;
                lab_AGLotNo16.Text = data.AGLotNo16;
                lab_AGLotNo17.Text = data.AGLotNo17;
                lab_AGLotNo18.Text = data.AGLotNo18;
                lab_AGLotNo19.Text = data.AGLotNo19;
                lab_AGLotNo20.Text = data.AGLotNo20;
                lab_AGLotNo21.Text = data.AGLotNo21;
                lab_AGLotNo22.Text = data.AGLotNo22;
                lab_AGLotNo23.Text = data.AGLotNo23;
                lab_AGLotNo24.Text = data.AGLotNo24;
                lab_AGLotNo25.Text = data.AGLotNo25;
                lab_AGLotNo26.Text = data.AGLotNo26;
                lab_AGLotNo27.Text = data.AGLotNo27;
                lab_AGLotNo28.Text = data.AGLotNo28;
                lab_AGLotNo29.Text = data.AGLotNo29;
                lab_AGLotNo30.Text = data.AGLotNo30;

                lab_QRCode1.Text = data.qrcode1;
                lab_QRCode2.Text = data.qrcode2;
                lab_QRCode3.Text = data.qrcode3;
                lab_QRCode4.Text = data.qrcode4;
                lab_QRCode5.Text = data.qrcode5;
                lab_QRCode6.Text = data.qrcode6;
                lab_QRCode7.Text = data.qrcode7;
                lab_QRCode8.Text = data.qrcode8;
                lab_QRCode9.Text = data.qrcode9;
                lab_QRCode10.Text = data.qrcode10;
                lab_QRCode11.Text = data.qrcode11;
                lab_QRCode12.Text = data.qrcode12;
                lab_QRCode13.Text = data.qrcode13;
                lab_QRCode14.Text = data.qrcode14;
                lab_QRCode15.Text = data.qrcode15;
                lab_QRCode16.Text = data.qrcode16;
                lab_QRCode17.Text = data.qrcode17;
                lab_QRCode18.Text = data.qrcode18;
                lab_QRCode19.Text = data.qrcode19;
                lab_QRCode20.Text = data.qrcode20;
                lab_QRCode21.Text = data.qrcode21;
                lab_QRCode22.Text = data.qrcode22;
                lab_QRCode23.Text = data.qrcode23;
                lab_QRCode24.Text = data.qrcode24;
                lab_QRCode25.Text = data.qrcode25;
                lab_QRCode26.Text = data.qrcode26;
                lab_QRCode27.Text = data.qrcode27;
                lab_QRCode28.Text = data.qrcode28;
                lab_QRCode29.Text = data.qrcode29;
                lab_QRCode30.Text = data.qrcode30;

                lab_rpmMix1.Text = data.rpmMix1;
                lab_rpmMix2.Text = data.rpmMix2;
                lab_rpmMix3.Text = data.rpmMix3;
                lab_rpmMix4.Text = data.rpmMix4;
                lab_rpmMix5.Text = data.rpmMix5;
                lab_rpmMix6.Text = data.rpmMix6;
                lab_rpmMix7.Text = data.rpmMix7;
                lab_rpmMix8.Text = data.rpmMix8;
                lab_rpmMix9.Text = data.rpmMix9;
                lab_rpmMix10.Text = data.rpmMix10;
                lab_rpmMix11.Text = data.rpmMix11;
                lab_rpmMix12.Text = data.rpmMix12;
                lab_rpmMix13.Text = data.rpmMix13;
                lab_rpmMix14.Text = data.rpmMix14;
                lab_rpmMix15.Text = data.rpmMix15;
                lab_rpmMix16.Text = data.rpmMix16;
                lab_rpmMix17.Text = data.rpmMix17;
                lab_rpmMix18.Text = data.rpmMix18;
                lab_rpmMix19.Text = data.rpmMix19;
                lab_rpmMix20.Text = data.rpmMix20;
                lab_rpmMix21.Text = data.rpmMix21;
                lab_rpmMix22.Text = data.rpmMix22;
                lab_rpmMix23.Text = data.rpmMix23;
                lab_rpmMix24.Text = data.rpmMix24;
                lab_rpmMix25.Text = data.rpmMix25;
                lab_rpmMix26.Text = data.rpmMix26;
                lab_rpmMix27.Text = data.rpmMix27;
                lab_rpmMix28.Text = data.rpmMix28;
                lab_rpmMix29.Text = data.rpmMix29;
                lab_rpmMix30.Text = data.rpmMix30;

                lab_totaltime1.Text = data.total1;
                lab_totaltime2.Text = data.total2;
                lab_totaltime3.Text = data.total3;
                lab_totaltime4.Text = data.total4;
                lab_totaltime5.Text = data.total5;
                lab_totaltime6.Text = data.total6;
                lab_totaltime7.Text = data.total7;
                lab_totaltime8.Text = data.total8;
                lab_totaltime9.Text = data.total9;
                lab_totaltime10.Text = data.total10;
                lab_totaltime11.Text = data.total11;
                lab_totaltime12.Text = data.total12;
                lab_totaltime13.Text = data.total13;
                lab_totaltime14.Text = data.total14;
                lab_totaltime15.Text = data.total15;
                lab_totaltime16.Text = data.total16;
                lab_totaltime17.Text = data.total17;
                lab_totaltime18.Text = data.total18;
                lab_totaltime19.Text = data.total19;
                lab_totaltime20.Text = data.total20;
                lab_totaltime21.Text = data.total21;
                lab_totaltime22.Text = data.total22;
                lab_totaltime23.Text = data.total23;
                lab_totaltime24.Text = data.total24;
                lab_totaltime25.Text = data.total25;
                lab_totaltime26.Text = data.total26;
                lab_totaltime27.Text = data.total27;
                lab_totaltime28.Text = data.total28;
                lab_totaltime29.Text = data.total29;
                lab_totaltime30.Text = data.total30;

                g.SaveLog(Properties.Settings.Default.MCNo + " Load State Completed");
                return 0;

            }

            if (File.Exists(g.PathState + Properties.Settings.Default.MCNop2 + ".xml"))
            {
                ReadXML2(g.PathState + Properties.Settings.Default.MCNop2 + ".xml", data);
                lab_Totallotinputp2.Text = data.qrLoopCountp2.ToString();
                lab_OpNop2.Text = data.opidinputp2;
                txt_starttimemixp2.Text = data.StartTimep2.ToString();
                txt_finishtimemixp2.Text = data.FinishTimep2.ToString();
                data.timenowp2 = DateTime.Now;
                if (data.totalp2 == "15")
                {
                    progressBar2.Value = data.progressbar2 / 9;
                    if (data.FinishTimep2 < data.timenowp2)
                    {
                        pic_StartMixp2.Image = Properties.Resources.StartGray2;
                        pic_EndMixp2.Enabled = true;
                        pic_EndMixp2.Image = Properties.Resources.EndRed;
                        progressBar2.Value = 100;
                    }
                }
                else
                {
                    progressBar2.Value = data.progressbar2 / 36;
                    if (data.FinishTimep2 < data.timenowp2)
                    {
                        pic_StartMixp2.Image = Properties.Resources.StartGray2;
                        pic_EndMixp2.Enabled = true;
                        pic_EndMixp2.Image = Properties.Resources.EndRed;
                        progressBar2.Value = 100;
                    }
                }

                lab_Date1p2.Text = data.date1p2;
                lab_Date2p2.Text = data.date2p2;
                lab_Date3p2.Text = data.date3p2;
                lab_Date4p2.Text = data.date4p2;
                lab_Date5p2.Text = data.date5p2;
                lab_Date6p2.Text = data.date6p2;
                lab_Date7p2.Text = data.date7p2;
                lab_Date8p2.Text = data.date8p2;
                lab_Date9p2.Text = data.date9p2;
                lab_Date10p2.Text = data.date10p2;
                lab_Date11p2.Text = data.date11p2;
                lab_Date12p2.Text = data.date12p2;
                lab_Date13p2.Text = data.date13p2;
                lab_Date14p2.Text = data.date14p2;
                lab_Date15p2.Text = data.date15p2;
                lab_Date16p2.Text = data.date16p2;
                lab_Date17p2.Text = data.date17p2;
                lab_Date18p2.Text = data.date18p2;
                lab_Date19p2.Text = data.date19p2;
                lab_Date20p2.Text = data.date20p2;
                lab_Date21p2.Text = data.date21p2;
                lab_Date22p2.Text = data.date22p2;
                lab_Date23p2.Text = data.date23p2;
                lab_Date24p2.Text = data.date24p2;
                lab_Date25p2.Text = data.date25p2;
                lab_Date26p2.Text = data.date26p2;
                lab_Date27p2.Text = data.date27p2;
                lab_Date28p2.Text = data.date28p2;
                lab_Date29p2.Text = data.date29p2;
                lab_Date30p2.Text = data.date30p2;

                lab_AGPasteType1p2.Text = data.AGPasteType1p2;
                lab_AGPasteType2p2.Text = data.AGPasteType2p2;
                lab_AGPasteType3p2.Text = data.AGPasteType3p2;
                lab_AGPasteType4p2.Text = data.AGPasteType4p2;
                lab_AGPasteType5p2.Text = data.AGPasteType5p2;
                lab_AGPasteType6p2.Text = data.AGPasteType6p2;
                lab_AGPasteType7p2.Text = data.AGPasteType7p2;
                lab_AGPasteType8p2.Text = data.AGPasteType8p2;
                lab_AGPasteType9p2.Text = data.AGPasteType9p2;
                lab_AGPasteType10p2.Text = data.AGPasteType10p2;
                lab_AGPasteType11p2.Text = data.AGPasteType11p2;
                lab_AGPasteType12p2.Text = data.AGPasteType12p2;
                lab_AGPasteType13p2.Text = data.AGPasteType13p2;
                lab_AGPasteType14p2.Text = data.AGPasteType14p2;
                lab_AGPasteType15p2.Text = data.AGPasteType15p2;
                lab_AGPasteType16p2.Text = data.AGPasteType16p2;
                lab_AGPasteType17p2.Text = data.AGPasteType17p2;
                lab_AGPasteType18p2.Text = data.AGPasteType18p2;
                lab_AGPasteType19p2.Text = data.AGPasteType19p2;
                lab_AGPasteType20p2.Text = data.AGPasteType20p2;
                lab_AGPasteType21p2.Text = data.AGPasteType21p2;
                lab_AGPasteType22p2.Text = data.AGPasteType22p2;
                lab_AGPasteType23p2.Text = data.AGPasteType23p2;
                lab_AGPasteType24p2.Text = data.AGPasteType24p2;
                lab_AGPasteType25p2.Text = data.AGPasteType25p2;
                lab_AGPasteType26p2.Text = data.AGPasteType26p2;
                lab_AGPasteType27p2.Text = data.AGPasteType27p2;
                lab_AGPasteType28p2.Text = data.AGPasteType28p2;
                lab_AGPasteType29p2.Text = data.AGPasteType29p2;
                lab_AGPasteType30p2.Text = data.AGPasteType30p2;

                lab_AGLotNo1p2.Text = data.AGLotNo1p2;
                lab_AGLotNo2p2.Text = data.AGLotNo2p2;
                lab_AGLotNo3p2.Text = data.AGLotNo3p2;
                lab_AGLotNo4p2.Text = data.AGLotNo4p2;
                lab_AGLotNo5p2.Text = data.AGLotNo5p2;
                lab_AGLotNo6p2.Text = data.AGLotNo6p2;
                lab_AGLotNo7p2.Text = data.AGLotNo7p2;
                lab_AGLotNo8p2.Text = data.AGLotNo8p2;
                lab_AGLotNo9p2.Text = data.AGLotNo9p2;
                lab_AGLotNo10p2.Text = data.AGLotNo10p2;
                lab_AGLotNo11p2.Text = data.AGLotNo11p2;
                lab_AGLotNo12p2.Text = data.AGLotNo12p2;
                lab_AGLotNo13p2.Text = data.AGLotNo13p2;
                lab_AGLotNo14p2.Text = data.AGLotNo14p2;
                lab_AGLotNo15p2.Text = data.AGLotNo15p2;
                lab_AGLotNo16p2.Text = data.AGLotNo16p2;
                lab_AGLotNo17p2.Text = data.AGLotNo17p2;
                lab_AGLotNo18p2.Text = data.AGLotNo18p2;
                lab_AGLotNo19p2.Text = data.AGLotNo19p2;
                lab_AGLotNo20p2.Text = data.AGLotNo20p2;
                lab_AGLotNo21p2.Text = data.AGLotNo21p2;
                lab_AGLotNo22p2.Text = data.AGLotNo22p2;
                lab_AGLotNo23p2.Text = data.AGLotNo23p2;
                lab_AGLotNo24p2.Text = data.AGLotNo24p2;
                lab_AGLotNo25p2.Text = data.AGLotNo25p2;
                lab_AGLotNo26p2.Text = data.AGLotNo26p2;
                lab_AGLotNo27p2.Text = data.AGLotNo27p2;
                lab_AGLotNo28p2.Text = data.AGLotNo28p2;
                lab_AGLotNo29p2.Text = data.AGLotNo29p2;
                lab_AGLotNo30p2.Text = data.AGLotNo30p2;

                lab_QRCode1p2.Text = data.qrcode1p2;
                lab_QRCode2p2.Text = data.qrcode2p2;
                lab_QRCode3p2.Text = data.qrcode3p2;
                lab_QRCode4p2.Text = data.qrcode4p2;
                lab_QRCode5p2.Text = data.qrcode5p2;
                lab_QRCode6p2.Text = data.qrcode6p2;
                lab_QRCode7p2.Text = data.qrcode7p2;
                lab_QRCode8p2.Text = data.qrcode8p2;
                lab_QRCode9p2.Text = data.qrcode9p2;
                lab_QRCode10p2.Text = data.qrcode10p2;
                lab_QRCode11p2.Text = data.qrcode11p2;
                lab_QRCode12p2.Text = data.qrcode12p2;
                lab_QRCode13p2.Text = data.qrcode13p2;
                lab_QRCode14p2.Text = data.qrcode14p2;
                lab_QRCode15p2.Text = data.qrcode15p2;
                lab_QRCode16p2.Text = data.qrcode16p2;
                lab_QRCode17p2.Text = data.qrcode17p2;
                lab_QRCode18p2.Text = data.qrcode18p2;
                lab_QRCode19p2.Text = data.qrcode19p2;
                lab_QRCode20p2.Text = data.qrcode20p2;
                lab_QRCode21p2.Text = data.qrcode21p2;
                lab_QRCode22p2.Text = data.qrcode22p2;
                lab_QRCode23p2.Text = data.qrcode23p2;
                lab_QRCode24p2.Text = data.qrcode24p2;
                lab_QRCode25p2.Text = data.qrcode25p2;
                lab_QRCode26p2.Text = data.qrcode26p2;
                lab_QRCode27p2.Text = data.qrcode27p2;
                lab_QRCode28p2.Text = data.qrcode28p2;
                lab_QRCode29p2.Text = data.qrcode29p2;
                lab_QRCode30p2.Text = data.qrcode30p2;

                lab_rpmMix1p2.Text = data.rpmMix1p2;
                lab_rpmMix2p2.Text = data.rpmMix2p2;
                lab_rpmMix3p2.Text = data.rpmMix3p2;
                lab_rpmMix4p2.Text = data.rpmMix4p2;
                lab_rpmMix5p2.Text = data.rpmMix5p2;
                lab_rpmMix6p2.Text = data.rpmMix6p2;
                lab_rpmMix7p2.Text = data.rpmMix7p2;
                lab_rpmMix8p2.Text = data.rpmMix8p2;
                lab_rpmMix9p2.Text = data.rpmMix9p2;
                lab_rpmMix10p2.Text = data.rpmMix10p2;
                lab_rpmMix11p2.Text = data.rpmMix11p2;
                lab_rpmMix12p2.Text = data.rpmMix12p2;
                lab_rpmMix13p2.Text = data.rpmMix13p2;
                lab_rpmMix14p2.Text = data.rpmMix14p2;
                lab_rpmMix15p2.Text = data.rpmMix15p2;
                lab_rpmMix16p2.Text = data.rpmMix16p2;
                lab_rpmMix17p2.Text = data.rpmMix17p2;
                lab_rpmMix18p2.Text = data.rpmMix18p2;
                lab_rpmMix19p2.Text = data.rpmMix19p2;
                lab_rpmMix20p2.Text = data.rpmMix20p2;
                lab_rpmMix21p2.Text = data.rpmMix21p2;
                lab_rpmMix22p2.Text = data.rpmMix22p2;
                lab_rpmMix23p2.Text = data.rpmMix23p2;
                lab_rpmMix24p2.Text = data.rpmMix24p2;
                lab_rpmMix25p2.Text = data.rpmMix25p2;
                lab_rpmMix26p2.Text = data.rpmMix26p2;
                lab_rpmMix27p2.Text = data.rpmMix27p2;
                lab_rpmMix28p2.Text = data.rpmMix28p2;
                lab_rpmMix29p2.Text = data.rpmMix29p2;
                lab_rpmMix30p2.Text = data.rpmMix30p2;

                lab_totaltime1p2.Text = data.total1p2;
                lab_totaltime2p2.Text = data.total2p2;
                lab_totaltime3p2.Text = data.total3p2;
                lab_totaltime4p2.Text = data.total4p2;
                lab_totaltime5p2.Text = data.total5p2;
                lab_totaltime6p2.Text = data.total6p2;
                lab_totaltime7p2.Text = data.total7p2;
                lab_totaltime8p2.Text = data.total8p2;
                lab_totaltime9p2.Text = data.total9p2;
                lab_totaltime10p2.Text = data.total10p2;
                lab_totaltime11p2.Text = data.total11p2;
                lab_totaltime12p2.Text = data.total12p2;
                lab_totaltime13p2.Text = data.total13p2;
                lab_totaltime14p2.Text = data.total14p2;
                lab_totaltime15p2.Text = data.total15p2;
                lab_totaltime16p2.Text = data.total16p2;
                lab_totaltime17p2.Text = data.total17p2;
                lab_totaltime18p2.Text = data.total18p2;
                lab_totaltime19p2.Text = data.total19p2;
                lab_totaltime20p2.Text = data.total20p2;
                lab_totaltime21p2.Text = data.total21p2;
                lab_totaltime22p2.Text = data.total22p2;
                lab_totaltime23p2.Text = data.total23p2;
                lab_totaltime24p2.Text = data.total24p2;
                lab_totaltime25p2.Text = data.total25p2;
                lab_totaltime26p2.Text = data.total26p2;
                lab_totaltime27p2.Text = data.total27p2;
                lab_totaltime28p2.Text = data.total28p2;
                lab_totaltime29p2.Text = data.total29p2;
                lab_totaltime30p2.Text = data.total30p2;


                g.SaveLog2(Properties.Settings.Default.MCNop2 + " Load State Completed");
                return 2;
            }

            else
            {
                return 1;
            }
        }

        private void clearAll()
        {
            txt_QRinput.Text = "";
            txt_OPinput.Text = "";
            txt_EnxLotMixTime.Text = "";
            txt_starttimemix.Text = "";
            txt_starttimemix.BackColor = SystemColors.Control;
            pic_StartMix.Image = Properties.Resources.StartGray;
            txt_finishtimemix.Text = "";
            lab_OpNo.Text = "";
            ProgressBar1.Value = 0;
            timer1.Stop();
            txt_QRinput.Select();
            qrLoopCount = 0;
            lab_Totallotinput.Text = "0";
            pic_StartMix.Enabled = false;
            pic_EndMix.Enabled = false;
            pic_EndMix.Image = Properties.Resources.EndGray;
            lab_coutdown.Text = "00:00";
            txt_TimeNewOut.Text = "";


            lab_Date1.Text = "";
            lab_Date2.Text = "";
            lab_Date3.Text = "";
            lab_Date4.Text = "";
            lab_Date5.Text = "";
            lab_Date6.Text = "";
            lab_Date7.Text = "";
            lab_Date8.Text = "";
            lab_Date9.Text = "";
            lab_Date10.Text = "";
            lab_Date11.Text = "";
            lab_Date12.Text = "";
            lab_Date13.Text = "";
            lab_Date14.Text = "";
            lab_Date15.Text = "";
            lab_Date16.Text = "";
            lab_Date17.Text = "";
            lab_Date18.Text = "";
            lab_Date19.Text = "";
            lab_Date20.Text = "";
            lab_Date21.Text = "";
            lab_Date22.Text = "";
            lab_Date23.Text = "";
            lab_Date24.Text = "";
            lab_Date25.Text = "";
            lab_Date26.Text = "";
            lab_Date27.Text = "";
            lab_Date28.Text = "";
            lab_Date29.Text = "";
            lab_Date30.Text = "";

            lab_AGPasteType1.Text = "";
            lab_AGPasteType2.Text = "";
            lab_AGPasteType3.Text = "";
            lab_AGPasteType4.Text = "";
            lab_AGPasteType5.Text = "";
            lab_AGPasteType6.Text = "";
            lab_AGPasteType7.Text = "";
            lab_AGPasteType8.Text = "";
            lab_AGPasteType9.Text = "";
            lab_AGPasteType10.Text = "";
            lab_AGPasteType11.Text = "";
            lab_AGPasteType12.Text = "";
            lab_AGPasteType13.Text = "";
            lab_AGPasteType14.Text = "";
            lab_AGPasteType15.Text = "";
            lab_AGPasteType16.Text = "";
            lab_AGPasteType17.Text = "";
            lab_AGPasteType18.Text = "";
            lab_AGPasteType19.Text = "";
            lab_AGPasteType20.Text = "";
            lab_AGPasteType21.Text = "";
            lab_AGPasteType22.Text = "";
            lab_AGPasteType23.Text = "";
            lab_AGPasteType24.Text = "";
            lab_AGPasteType25.Text = "";
            lab_AGPasteType26.Text = "";
            lab_AGPasteType27.Text = "";
            lab_AGPasteType28.Text = "";
            lab_AGPasteType29.Text = "";
            lab_AGPasteType30.Text = "";

            lab_AGLotNo1.Text = "";
            lab_AGLotNo2.Text = "";
            lab_AGLotNo3.Text = "";
            lab_AGLotNo4.Text = "";
            lab_AGLotNo5.Text = "";
            lab_AGLotNo6.Text = "";
            lab_AGLotNo7.Text = "";
            lab_AGLotNo8.Text = "";
            lab_AGLotNo9.Text = "";
            lab_AGLotNo10.Text = "";
            lab_AGLotNo11.Text = "";
            lab_AGLotNo12.Text = "";
            lab_AGLotNo13.Text = "";
            lab_AGLotNo14.Text = "";
            lab_AGLotNo15.Text = "";
            lab_AGLotNo16.Text = "";
            lab_AGLotNo17.Text = "";
            lab_AGLotNo18.Text = "";
            lab_AGLotNo19.Text = "";
            lab_AGLotNo20.Text = "";
            lab_AGLotNo21.Text = "";
            lab_AGLotNo22.Text = "";
            lab_AGLotNo23.Text = "";
            lab_AGLotNo24.Text = "";
            lab_AGLotNo25.Text = "";
            lab_AGLotNo26.Text = "";
            lab_AGLotNo27.Text = "";
            lab_AGLotNo28.Text = "";
            lab_AGLotNo29.Text = "";
            lab_AGLotNo30.Text = "";

            lab_QRCode1.Text = "";
            lab_QRCode2.Text = "";
            lab_QRCode3.Text = "";
            lab_QRCode4.Text = "";
            lab_QRCode5.Text = "";
            lab_QRCode6.Text = "";
            lab_QRCode7.Text = "";
            lab_QRCode8.Text = "";
            lab_QRCode9.Text = "";
            lab_QRCode10.Text = "";
            lab_QRCode11.Text = "";
            lab_QRCode12.Text = "";
            lab_QRCode13.Text = "";
            lab_QRCode14.Text = "";
            lab_QRCode15.Text = "";
            lab_QRCode16.Text = "";
            lab_QRCode17.Text = "";
            lab_QRCode18.Text = "";
            lab_QRCode19.Text = "";
            lab_QRCode20.Text = "";
            lab_QRCode21.Text = "";
            lab_QRCode22.Text = "";
            lab_QRCode23.Text = "";
            lab_QRCode24.Text = "";
            lab_QRCode25.Text = "";
            lab_QRCode26.Text = "";
            lab_QRCode27.Text = "";
            lab_QRCode28.Text = "";
            lab_QRCode29.Text = "";
            lab_QRCode30.Text = "";

            lab_rpmMix1.Text = "";
            lab_rpmMix2.Text = "";
            lab_rpmMix3.Text = "";
            lab_rpmMix4.Text = "";
            lab_rpmMix5.Text = "";
            lab_rpmMix6.Text = "";
            lab_rpmMix7.Text = "";
            lab_rpmMix8.Text = "";
            lab_rpmMix9.Text = "";
            lab_rpmMix10.Text = "";
            lab_rpmMix11.Text = "";
            lab_rpmMix12.Text = "";
            lab_rpmMix13.Text = "";
            lab_rpmMix14.Text = "";
            lab_rpmMix15.Text = "";
            lab_rpmMix16.Text = "";
            lab_rpmMix17.Text = "";
            lab_rpmMix18.Text = "";
            lab_rpmMix19.Text = "";
            lab_rpmMix20.Text = "";
            lab_rpmMix21.Text = "";
            lab_rpmMix22.Text = "";
            lab_rpmMix23.Text = "";
            lab_rpmMix24.Text = "";
            lab_rpmMix25.Text = "";
            lab_rpmMix26.Text = "";
            lab_rpmMix27.Text = "";
            lab_rpmMix28.Text = "";
            lab_rpmMix29.Text = "";
            lab_rpmMix30.Text = "";

            lab_totaltime1.Text = "";
            lab_totaltime2.Text = "";
            lab_totaltime3.Text = "";
            lab_totaltime4.Text = "";
            lab_totaltime5.Text = "";
            lab_totaltime6.Text = "";
            lab_totaltime7.Text = "";
            lab_totaltime8.Text = "";
            lab_totaltime9.Text = "";
            lab_totaltime10.Text = "";
            lab_totaltime11.Text = "";
            lab_totaltime12.Text = "";
            lab_totaltime13.Text = "";
            lab_totaltime14.Text = "";
            lab_totaltime15.Text = "";
            lab_totaltime16.Text = "";
            lab_totaltime17.Text = "";
            lab_totaltime18.Text = "";
            lab_totaltime19.Text = "";
            lab_totaltime20.Text = "";
            lab_totaltime21.Text = "";
            lab_totaltime22.Text = "";
            lab_totaltime23.Text = "";
            lab_totaltime24.Text = "";
            lab_totaltime25.Text = "";
            lab_totaltime26.Text = "";
            lab_totaltime27.Text = "";
            lab_totaltime28.Text = "";
            lab_totaltime29.Text = "";
            lab_totaltime30.Text = "";


        }

        private void clearAllp2()
        {
            txt_QRinputp2.Text = "";
            txt_OPinputp2.Text = "";
            txt_EnxLotMixTimep2.Text = "";
            txt_starttimemixp2.Text = "";
            txt_starttimemixp2.BackColor = SystemColors.Control;
            pic_StartMixp2.Image = Properties.Resources.StartGray;
            txt_finishtimemixp2.Text = "";
            lab_Totallotinputp2.Text = "";
            lab_OpNop2.Text = "";
            progressBar2.Value = 0;
            timer2.Stop();
            txt_QRinputp2.Select();
            qrLoopCountp2 = 0;
            lab_Totallotinputp2.Text = "0";
            pic_StartMixp2.Enabled = false;
            pic_EndMixp2.Enabled = false;
            pic_EndMixp2.Image = Properties.Resources.EndGray;
            lab_coutdownp2.Text = "00:00";
            txt_TimeNewOutp2.Text = "";

            lab_Date1p2.Text = "";
            lab_Date2p2.Text = "";
            lab_Date3p2.Text = "";
            lab_Date4p2.Text = "";
            lab_Date5p2.Text = "";
            lab_Date6p2.Text = "";
            lab_Date7p2.Text = "";
            lab_Date8p2.Text = "";
            lab_Date9p2.Text = "";
            lab_Date10p2.Text = "";
            lab_Date11p2.Text = "";
            lab_Date12p2.Text = "";
            lab_Date13p2.Text = "";
            lab_Date14p2.Text = "";
            lab_Date15p2.Text = "";
            lab_Date16p2.Text = "";
            lab_Date17p2.Text = "";
            lab_Date18p2.Text = "";
            lab_Date19p2.Text = "";
            lab_Date20p2.Text = "";
            lab_Date21p2.Text = "";
            lab_Date22p2.Text = "";
            lab_Date23p2.Text = "";
            lab_Date24p2.Text = "";
            lab_Date25p2.Text = "";
            lab_Date26p2.Text = "";
            lab_Date27p2.Text = "";
            lab_Date28p2.Text = "";
            lab_Date29p2.Text = "";
            lab_Date30p2.Text = "";

            lab_AGPasteType1p2.Text = "";
            lab_AGPasteType2p2.Text = "";
            lab_AGPasteType3p2.Text = "";
            lab_AGPasteType4p2.Text = "";
            lab_AGPasteType5p2.Text = "";
            lab_AGPasteType6p2.Text = "";
            lab_AGPasteType7p2.Text = "";
            lab_AGPasteType8p2.Text = "";
            lab_AGPasteType9p2.Text = "";
            lab_AGPasteType10p2.Text = "";
            lab_AGPasteType11p2.Text = "";
            lab_AGPasteType12p2.Text = "";
            lab_AGPasteType13p2.Text = "";
            lab_AGPasteType14p2.Text = "";
            lab_AGPasteType15p2.Text = "";
            lab_AGPasteType16p2.Text = "";
            lab_AGPasteType17p2.Text = "";
            lab_AGPasteType18p2.Text = "";
            lab_AGPasteType19p2.Text = "";
            lab_AGPasteType20p2.Text = "";
            lab_AGPasteType21p2.Text = "";
            lab_AGPasteType22p2.Text = "";
            lab_AGPasteType23p2.Text = "";
            lab_AGPasteType24p2.Text = "";
            lab_AGPasteType25p2.Text = "";
            lab_AGPasteType26p2.Text = "";
            lab_AGPasteType27p2.Text = "";
            lab_AGPasteType28p2.Text = "";
            lab_AGPasteType29p2.Text = "";
            lab_AGPasteType30p2.Text = "";

            lab_AGLotNo1p2.Text = "";
            lab_AGLotNo2p2.Text = "";
            lab_AGLotNo3p2.Text = "";
            lab_AGLotNo4p2.Text = "";
            lab_AGLotNo5p2.Text = "";
            lab_AGLotNo6p2.Text = "";
            lab_AGLotNo7p2.Text = "";
            lab_AGLotNo8p2.Text = "";
            lab_AGLotNo9p2.Text = "";
            lab_AGLotNo10p2.Text = "";
            lab_AGLotNo11p2.Text = "";
            lab_AGLotNo12p2.Text = "";
            lab_AGLotNo13p2.Text = "";
            lab_AGLotNo14p2.Text = "";
            lab_AGLotNo15p2.Text = "";
            lab_AGLotNo16p2.Text = "";
            lab_AGLotNo17p2.Text = "";
            lab_AGLotNo18p2.Text = "";
            lab_AGLotNo19p2.Text = "";
            lab_AGLotNo20p2.Text = "";
            lab_AGLotNo21p2.Text = "";
            lab_AGLotNo22p2.Text = "";
            lab_AGLotNo23p2.Text = "";
            lab_AGLotNo24p2.Text = "";
            lab_AGLotNo25p2.Text = "";
            lab_AGLotNo26p2.Text = "";
            lab_AGLotNo27p2.Text = "";
            lab_AGLotNo28p2.Text = "";
            lab_AGLotNo29p2.Text = "";
            lab_AGLotNo30p2.Text = "";

            lab_QRCode1p2.Text = "";
            lab_QRCode2p2.Text = "";
            lab_QRCode3p2.Text = "";
            lab_QRCode4p2.Text = "";
            lab_QRCode5p2.Text = "";
            lab_QRCode6p2.Text = "";
            lab_QRCode7p2.Text = "";
            lab_QRCode8p2.Text = "";
            lab_QRCode9p2.Text = "";
            lab_QRCode10p2.Text = "";
            lab_QRCode11p2.Text = "";
            lab_QRCode12p2.Text = "";
            lab_QRCode13p2.Text = "";
            lab_QRCode14p2.Text = "";
            lab_QRCode15p2.Text = "";
            lab_QRCode16p2.Text = "";
            lab_QRCode17p2.Text = "";
            lab_QRCode18p2.Text = "";
            lab_QRCode19p2.Text = "";
            lab_QRCode20p2.Text = "";
            lab_QRCode21p2.Text = "";
            lab_QRCode22p2.Text = "";
            lab_QRCode23p2.Text = "";
            lab_QRCode24p2.Text = "";
            lab_QRCode25p2.Text = "";
            lab_QRCode26p2.Text = "";
            lab_QRCode27p2.Text = "";
            lab_QRCode28p2.Text = "";
            lab_QRCode29p2.Text = "";
            lab_QRCode30p2.Text = "";

            lab_rpmMix1p2.Text = "";
            lab_rpmMix2p2.Text = "";
            lab_rpmMix3p2.Text = "";
            lab_rpmMix4p2.Text = "";
            lab_rpmMix5p2.Text = "";
            lab_rpmMix6p2.Text = "";
            lab_rpmMix7p2.Text = "";
            lab_rpmMix8p2.Text = "";
            lab_rpmMix9p2.Text = "";
            lab_rpmMix10p2.Text = "";
            lab_rpmMix11p2.Text = "";
            lab_rpmMix12p2.Text = "";
            lab_rpmMix13p2.Text = "";
            lab_rpmMix14p2.Text = "";
            lab_rpmMix15p2.Text = "";
            lab_rpmMix16p2.Text = "";
            lab_rpmMix17p2.Text = "";
            lab_rpmMix18p2.Text = "";
            lab_rpmMix19p2.Text = "";
            lab_rpmMix20p2.Text = "";
            lab_rpmMix21p2.Text = "";
            lab_rpmMix22p2.Text = "";
            lab_rpmMix23p2.Text = "";
            lab_rpmMix24p2.Text = "";
            lab_rpmMix25p2.Text = "";
            lab_rpmMix26p2.Text = "";
            lab_rpmMix27p2.Text = "";
            lab_rpmMix28p2.Text = "";
            lab_rpmMix29p2.Text = "";
            lab_rpmMix30p2.Text = "";

            lab_totaltime1p2.Text = "";
            lab_totaltime2p2.Text = "";
            lab_totaltime3p2.Text = "";
            lab_totaltime4p2.Text = "";
            lab_totaltime5p2.Text = "";
            lab_totaltime6p2.Text = "";
            lab_totaltime7p2.Text = "";
            lab_totaltime8p2.Text = "";
            lab_totaltime9p2.Text = "";
            lab_totaltime10p2.Text = "";
            lab_totaltime11p2.Text = "";
            lab_totaltime12p2.Text = "";
            lab_totaltime13p2.Text = "";
            lab_totaltime14p2.Text = "";
            lab_totaltime15p2.Text = "";
            lab_totaltime16p2.Text = "";
            lab_totaltime17p2.Text = "";
            lab_totaltime18p2.Text = "";
            lab_totaltime19p2.Text = "";
            lab_totaltime20p2.Text = "";
            lab_totaltime21p2.Text = "";
            lab_totaltime22p2.Text = "";
            lab_totaltime23p2.Text = "";
            lab_totaltime24p2.Text = "";
            lab_totaltime25p2.Text = "";
            lab_totaltime26p2.Text = "";
            lab_totaltime27p2.Text = "";
            lab_totaltime28p2.Text = "";
            lab_totaltime29p2.Text = "";
            lab_totaltime30p2.Text = "";


        }

        private void txt_QRinput_KeyDown(object sender, KeyEventArgs e)
        {
            TextBox tbx = (TextBox)sender;
            if (e.KeyCode == Keys.Enter)
            {
                // Allow material lookup with the port disabled, without starting a mix.
                if (IsPortDisabled(Properties.Settings.Default.USBPort1) ||
                    (lbcomportChk.Text == "Connected Port1" & lb_Mixlog01.Text != ""))
                {

                    if (qrLoopCount < 30)
                    {
                        QRScan = txt_QRinput.Text;
                        ScanInput = QRScan.Trim('\r', '\n');

                        //************************************************************************
                        //if (ScanInput.Length == 25)
                        //{
                        //    //data.AGPasteType1 = data.AGPasteType;
                        //    data.AGPasteType1 = "CRM1033BT/36g";
                        //    lab_AGPasteType1.Text = data.AGPasteType1;
                        //    //data.AGLotNo1 = data.AGLotNo;
                        //    data.AGLotNo1 = "5062260";
                        //    lab_AGLotNo1.Text = data.AGLotNo1;
                        //    //data.date1 = data.date;
                        //    data.date1 = DateTime.Now.ToString();
                        //    lab_Date1.Text = data.date1;
                        //    //data.qrcode1 = data.qrcode;
                        //    data.qrcode1 = "022510240024";
                        //    lab_QRCode1.Text = data.qrcode1;
                        //    data.rpmMix = "480";
                        //    data.rpmMix1 = data.rpmMix;
                        //    lab_rpmMix1.Text = data.rpmMix1;
                        //    data.total = "15";
                        //    data.total1 = data.total;
                        //    lab_totaltime1.Text = data.total1;
                        //    //txt_TimeNewOut.Text = data.TransactionDate;
                        //    txt_TimeNewOut.Text = DateTime.Now.ToString();
                        //    data.Stock1 = "534331";
                        //    txt_QRinput.Clear();
                        //    qrLoopCount = qrLoopCount + 1;
                        //    data.qrLoopCount = qrLoopCount;
                        //    return;
                        //}
                        //***************************************************************************

                        if ((ScanInput.Length == 11 || ScanInput.Length == 12) & (ScanInput != lab_QRCode1.Text & ScanInput != lab_QRCode2.Text & ScanInput != lab_QRCode3.Text & ScanInput != lab_QRCode4.Text &
                               ScanInput != lab_QRCode5.Text & ScanInput != lab_QRCode6.Text & ScanInput != lab_QRCode7.Text & ScanInput != lab_QRCode8.Text & ScanInput != lab_QRCode9p2.Text &
                               ScanInput != lab_QRCode10.Text & ScanInput != lab_QRCode11.Text & ScanInput != lab_QRCode12.Text & ScanInput != lab_QRCode13.Text & ScanInput != lab_QRCode14.Text &
                               ScanInput != lab_QRCode15.Text & ScanInput != lab_QRCode16.Text & ScanInput != lab_QRCode17.Text & ScanInput != lab_QRCode18.Text & ScanInput != lab_QRCode19.Text &
                               ScanInput != lab_QRCode20.Text & ScanInput != lab_QRCode21.Text & ScanInput != lab_QRCode22.Text & ScanInput != lab_QRCode23.Text & ScanInput != lab_QRCode24.Text &
                               ScanInput != lab_QRCode25.Text & ScanInput != lab_QRCode26.Text & ScanInput != lab_QRCode27.Text & ScanInput != lab_QRCode28.Text & ScanInput != lab_QRCode29.Text & ScanInput != lab_QRCode30.Text
                               & ScanInput != lab_QRCode1p2.Text & ScanInput != lab_QRCode2p2.Text & ScanInput != lab_QRCode3p2.Text & ScanInput != lab_QRCode4p2.Text &
                               ScanInput != lab_QRCode5p2.Text & ScanInput != lab_QRCode6p2.Text & ScanInput != lab_QRCode7p2.Text & ScanInput != lab_QRCode8p2.Text & ScanInput != lab_QRCode9p2.Text &
                               ScanInput != lab_QRCode10p2.Text & ScanInput != lab_QRCode11p2.Text & ScanInput != lab_QRCode12p2.Text & ScanInput != lab_QRCode13p2.Text & ScanInput != lab_QRCode14p2.Text &
                               ScanInput != lab_QRCode15p2.Text & ScanInput != lab_QRCode16p2.Text & ScanInput != lab_QRCode17p2.Text & ScanInput != lab_QRCode18p2.Text & ScanInput != lab_QRCode19p2.Text &
                               ScanInput != lab_QRCode20p2.Text & ScanInput != lab_QRCode21p2.Text & ScanInput != lab_QRCode22p2.Text & ScanInput != lab_QRCode23p2.Text & ScanInput != lab_QRCode24p2.Text &
                               ScanInput != lab_QRCode25p2.Text & ScanInput != lab_QRCode26p2.Text & ScanInput != lab_QRCode27p2.Text & ScanInput != lab_QRCode28p2.Text & ScanInput != lab_QRCode29p2.Text & ScanInput != lab_QRCode30p2.Text))
                        {

                            qrLoopCount = qrLoopCount + 1;
                            data.qrLoopCount = qrLoopCount;

                            lab_Totallotinput.Text = qrLoopCount.ToString();
                            QRCode = ScanInput;
                            if (ScanInput.Length == 12)
                            {
                                QRCode.Trim();
                                using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
                                {

                                    string strrr = "SELECT [ID],[MaterialModel],[MakerLotNo] FROM [DBx].[MAT].[StockItem] WHERE QRCode = @QRCode";
                                    using (SqlCommand cmd = new SqlCommand(strrr, con))
                                    {
                                        con.Open();
                                        cmd.Parameters.Clear();
                                        cmd.Parameters.Add("QRCode", SqlDbType.VarChar).Value = ScanInput;
                                        using (SqlDataReader rd = cmd.ExecuteReader()) ////////////////////////////////////////
                                        {
                                            if (rd.HasRows)
                                            {
                                                DataTable dt = new DataTable();
                                                dt.Load(rd);
                                                IDMAT = (dt.Rows[0]["ID"].ToString()).ToString();
                                            }
                                        }
                                        con.Close();
                                    }
                                }
                            }
                            else if (ScanInput.Length == 6)
                            {
                                IDMAT = QRCode.Substring(0, 6).Trim();
                            }
                            else
                            {
                                IDMAT = QRCode.Substring(4, 6).Trim();
                            }


                            using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
                            {


                                try
                                {
                                    con.Open();
                                }
                                catch (Exception ex)
                                {
                                    g.SaveErrLog("[CONNECTION ERROR] " + ex.Message);
                                    MessageBox.Show("[CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    return;
                                }

                                string str1 = "SELECT [TransactionDate] FROM [DBx].[MAT].[Transaction] WHERE TransactionType = 'New Out' and StockItemID = " + IDMAT;
                                using (SqlCommand cmd = new SqlCommand(str1, con))
                                {
                                    SqlDataReader reader = cmd.ExecuteReader();
                                    if (reader.HasRows)
                                    {
                                        DataTable dt = new DataTable();
                                        dt.Load(reader);
                                        data.TransactionDate = (dt.Rows[0]["TransactionDate"].ToString()).ToString();
                                    }
                                    else
                                    {

                                        g.SaveErrLog("GET TransactionDate ERROR [" + tbx.Text + "]");
                                        //MessageBox.Show("การนำหลอดเก็บสารออกไม่ถูกต้อง หรือไม่พบข้อมูลการนำออกของหลอดเก็บสารนี้ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                        MessageBox.Show("Incorrect removal of the storage tube or no removal information of this storage tube is found.(Call 2648 check transaction data.) [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                        qrLoopCount = qrLoopCount - 1;
                                        lab_Totallotinput.Text = qrLoopCount.ToString();
                                        txt_QRinput.Clear();
                                        return;
                                    }
                                }
                                DateTime DTN = DateTime.Now;
                                DateTime DTTransactionDate = DateTime.Parse(data.TransactionDate);
                                TimeSpan TS = DTN - DTTransactionDate;
                                string Transacdate, TransacHour;
                                Transacdate = TS.Days.ToString();
                                TransacHour = TS.Hours.ToString();
                                int dtTransacdate = Int32.Parse(Transacdate);
                                int hrTransacHour = Int32.Parse(TransacHour);
                                if (hrTransacHour < 3 && dtTransacdate < 1)
                                {
                                    g.SaveErrLog("GET TransactionDate ERROR 3 Hr. [" + tbx.Text + " " + data.TransactionDate + "]");
                                    //MessageBox.Show("ไม่สามารถ INPUT ได้ เนื่องจากการนำหลอดเก็บสารออกมาพักไว้ < 3 Hr. ไม่ตรงตามเงื่อนไข กรุณาพักสารไว้รอและ Input ใหม่ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    MessageBox.Show("Unable to INPUT due to the removal of the tube to let it rest < 3 Hrs. Do not meet the condition. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    qrLoopCount = qrLoopCount - 1;
                                    lab_Totallotinput.Text = qrLoopCount.ToString();
                                    txt_QRinput.Clear();
                                    return;
                                }
                                else
                                {
                                    string str = "SELECT [ID],[MaterialModel],[MakerLotNo] FROM [DBx].[MAT].[StockItem] WHERE ID = " + IDMAT;
                                    using (SqlCommand cmd = new SqlCommand(str, con))
                                    {
                                        SqlDataReader reader = cmd.ExecuteReader();
                                        if (reader.HasRows)
                                        {
                                            DataTable dt = new DataTable();
                                            dt.Load(reader);
                                            data.AGLotNo = (dt.Rows[0]["MakerLotNo"].ToString()).ToString();
                                            data.AGPasteType = (dt.Rows[0]["MaterialModel"].ToString()).ToString();
                                            data.date = DateTime.Now.ToString("yyyy-MM-dd");
                                            if (ScanInput.Length == 12)
                                            {
                                                data.qrcode = ScanInput;
                                            }
                                            else if (ScanInput.Length == 6)
                                            {
                                                data.qrcode = "MAT," + QRCode.Substring(0, 6).Trim() + ".";
                                            }
                                            else
                                            {
                                                data.qrcode = "MAT," + QRCode.Substring(4, 6).Trim() + ".";
                                            }
                                            data.rpmMix = "480";
                                            data.totalmin15 = "15"; // STD.ตั้งไว้ 5 +- 10 นาที ใช้ 15 นาที
                                            data.totalmin60 = "60"; // STD.ตั้งไว้ 60 +- 70 นาที ใช้ 60 นาที


                                            if (data.AGPasteType != "CRM-1083L/10G" && data.AGPasteType != "CRM-1083L/5G")
                                            {
                                                data.total = data.totalmin15;
                                            }
                                            else
                                            {
                                                data.total = data.totalmin60;
                                            }
                                            if (qrLoopCount > 1 && data.total != lab_totaltime1.Text)
                                            {
                                                g.SaveErrLog("GET MaterialModel ERROR [" + tbx.Text + "]");
                                                //MessageBox.Show("MaterialModel ไม่ถูกต้อง หรือไม่ใช่ MaterialModel กลุ่มเดียวกัน  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                                MessageBox.Show("MaterialModel is incorrect or not the MaterialModel group. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                                qrLoopCount = qrLoopCount - 1;
                                                lab_Totallotinput.Text = qrLoopCount.ToString();
                                                txt_QRinput.Clear();
                                                return;
                                            }
                                        }
                                        else
                                        {
                                            g.SaveErrLog("GET MaterialModel ERROR [" + tbx.Text + "]");
                                            //MessageBox.Show("MaterialModel ไม่ถูกต้อง หรือไม่พบข้อมูล MaterialModel นี้ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("MaterialModel is invalid or this MaterialModel information is not found. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCount = qrLoopCount - 1;
                                            lab_Totallotinput.Text = qrLoopCount.ToString();
                                            txt_QRinput.Clear();
                                            return;
                                        }
                                    }
                                    ////////////////////////เปิด ด้วย
                                    if (hrTransacHour > 5 || dtTransacdate > 5)  // 0 kent
                                    {
                                        if (data.total == "15" && dtTransacdate > 2)
                                        {
                                            g.SaveErrLog("Input MaterialModel Error [" + tbx.Text + "]");
                                            //MessageBox.Show("MaterialModel หมดอายุการใช้งานเนื่องจากเกิน STD. 2 วัน  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("MaterialModel Expires due to exceeding STD. 2 Days  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCount = qrLoopCount - 1;
                                            lab_Totallotinput.Text = qrLoopCount.ToString();
                                            txt_QRinput.Clear();
                                            return;
                                        }
                                        else if (data.total == "60" && dtTransacdate > 4)
                                        {
                                            g.SaveErrLog("Input MaterialModel Error [" + tbx.Text + "]");
                                            //MessageBox.Show("MaterialModel หมดอายุการใช้งานเนื่องจากเกิน STD. 4 วัน  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("MaterialModel Expires due to exceeding STD. 4 Days  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCount = qrLoopCount - 1;
                                            lab_Totallotinput.Text = qrLoopCount.ToString();
                                            txt_QRinput.Clear();
                                            return;
                                        }
                                        else
                                        {
                                            g.SaveErrLog("GET TransactionDate ERROR 3 Hr. [" + tbx.Text + "]");
                                            //MessageBox.Show("ไม่สามารถ INPUT ได้ เนื่องจากการนำหลอดเก็บสารออกมาพักไว้ > 5 Hr. ไม่ตรงตามเงื่อนไข กรุณาติดต่อ QC [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("Unable to INPUT due to the removal of the storage tube and resting > 5 Hrs. Do not meet the condition, Please contact QC. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCount = qrLoopCount - 1;
                                            lab_Totallotinput.Text = qrLoopCount.ToString();
                                            txt_QRinput.Clear();
                                            return;
                                        }
                                    }
                                    else
                                    {
                                        g.SaveLog("INPUT [" + tbx.Text + "]");
                                    }
                                }
                                con.Close();
                            }
                        }
                        else
                        {
                            //g.SaveErrLog("SCAN ERROR กรุณาตรวจสอบ QRCode / INPUT QRCode [" + tbx.Text + "]");
                            //MessageBox.Show("SCAN ERROR กรุณาตรวจสอบ QRCode / INPUT QRCode [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            g.SaveErrLog("SCAN ERROR Please check QRCode / INPUT QRCode [" + tbx.Text + "]");
                            MessageBox.Show("SCAN ERROR Please check QRCode / INPUT QRCode [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txt_QRinput.Text = "";
                            txt_QRinput.Focus();
                            return;
                        }
                    }
                    else
                    {
                        //g.SaveErrLog("SCAN ERROR กรุณาตรวจสอบจำนวน INPUT มากกว่า 30  [" + tbx.Text + "]");
                        //MessageBox.Show("SCAN ERROR กรุณาตรวจสอบจำนวน INPUT มากกว่า 30  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        g.SaveErrLog("SCAN ERROR PLEASE CHECK THE NUMBER OF INPUT MORE THAN 30  [" + tbx.Text + "]");
                        MessageBox.Show("SCAN ERROR PLEASE CHECK THE NUMBER OF INPUT MORE THAN 30  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        lab_Totallotinput.Text = qrLoopCount.ToString();
                        txt_QRinput.Clear();
                        return;
                    }

                    g.SaveLog(Properties.Settings.Default.MCNo + " INPUT LOT [" + txt_QRinput.Text.Trim() + "]");

                    if (!string.IsNullOrEmpty(txt_QRinput.Text))
                    {
                        txt_QRinput.Select();
                    }
                    else
                    {
                        clearAll();
                        txt_QRinput.Select();
                    }
                    switch (qrLoopCount)
                    {
                        case 1:
                            data.AGPasteType1 = data.AGPasteType;
                            lab_AGPasteType1.Text = data.AGPasteType1;
                            data.AGLotNo1 = data.AGLotNo;
                            lab_AGLotNo1.Text = data.AGLotNo1;
                            data.date1 = data.date;
                            lab_Date1.Text = data.date1;
                            data.qrcode1 = data.qrcode;
                            lab_QRCode1.Text = data.qrcode1;
                            data.rpmMix1 = data.rpmMix;
                            lab_rpmMix1.Text = data.rpmMix1;
                            data.total1 = data.total;
                            lab_totaltime1.Text = data.total1;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock1 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 2:
                            data.AGPasteType2 = data.AGPasteType;
                            lab_AGPasteType2.Text = data.AGPasteType2;
                            data.AGLotNo2 = data.AGLotNo;
                            lab_AGLotNo2.Text = data.AGLotNo2;
                            data.date2 = data.date;
                            lab_Date2.Text = data.date2;
                            data.qrcode2 = data.qrcode;
                            lab_QRCode2.Text = data.qrcode2;
                            data.rpmMix2 = data.rpmMix;
                            lab_rpmMix2.Text = data.rpmMix2;
                            data.total2 = data.total;
                            lab_totaltime2.Text = data.total2;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock2 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 3:
                            data.AGPasteType3 = data.AGPasteType;
                            lab_AGPasteType3.Text = data.AGPasteType3;
                            data.AGLotNo3 = data.AGLotNo;
                            lab_AGLotNo3.Text = data.AGLotNo3;
                            data.date3 = data.date;
                            lab_Date3.Text = data.date3;
                            data.qrcode3 = data.qrcode;
                            lab_QRCode3.Text = data.qrcode3;
                            data.rpmMix3 = data.rpmMix;
                            lab_rpmMix3.Text = data.rpmMix3;
                            data.total3 = data.total;
                            lab_totaltime3.Text = data.total3;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock3 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 4:
                            data.AGPasteType4 = data.AGPasteType;
                            lab_AGPasteType4.Text = data.AGPasteType4;
                            data.AGLotNo4 = data.AGLotNo;
                            lab_AGLotNo4.Text = data.AGLotNo4;
                            data.date4 = data.date;
                            lab_Date4.Text = data.date4;
                            data.qrcode4 = data.qrcode;
                            lab_QRCode4.Text = data.qrcode4;
                            data.rpmMix4 = data.rpmMix;
                            lab_rpmMix4.Text = data.rpmMix4;
                            data.total4 = data.total;
                            lab_totaltime4.Text = data.total4;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock4 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 5:
                            data.AGPasteType5 = data.AGPasteType;
                            lab_AGPasteType5.Text = data.AGPasteType5;
                            data.AGLotNo5 = data.AGLotNo;
                            lab_AGLotNo5.Text = data.AGLotNo5;
                            data.date5 = data.date;
                            lab_Date5.Text = data.date5;
                            data.qrcode5 = data.qrcode;
                            lab_QRCode5.Text = data.qrcode5;
                            data.rpmMix5 = data.rpmMix;
                            lab_rpmMix5.Text = data.rpmMix5;
                            data.total5 = data.total;
                            lab_totaltime5.Text = data.total5;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock5 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 6:
                            data.AGPasteType6 = data.AGPasteType;
                            lab_AGPasteType6.Text = data.AGPasteType6;
                            data.AGLotNo6 = data.AGLotNo;
                            lab_AGLotNo6.Text = data.AGLotNo6;
                            data.date6 = data.date;
                            lab_Date6.Text = data.date6;
                            data.qrcode6 = data.qrcode;
                            lab_QRCode6.Text = data.qrcode6;
                            data.rpmMix6 = data.rpmMix;
                            lab_rpmMix6.Text = data.rpmMix6;
                            data.total6 = data.total;
                            lab_totaltime6.Text = data.total6;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock6 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 7:
                            data.AGPasteType7 = data.AGPasteType;
                            lab_AGPasteType7.Text = data.AGPasteType7;
                            data.AGLotNo7 = data.AGLotNo;
                            lab_AGLotNo7.Text = data.AGLotNo7;
                            data.date7 = data.date;
                            lab_Date7.Text = data.date7;
                            data.qrcode7 = data.qrcode;
                            lab_QRCode7.Text = data.qrcode7;
                            data.rpmMix7 = data.rpmMix;
                            lab_rpmMix7.Text = data.rpmMix7;
                            data.total7 = data.total;
                            lab_totaltime7.Text = data.total7;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock7 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 8:
                            data.AGPasteType8 = data.AGPasteType;
                            lab_AGPasteType8.Text = data.AGPasteType8;
                            data.AGLotNo8 = data.AGLotNo;
                            lab_AGLotNo8.Text = data.AGLotNo8;
                            data.date8 = data.date;
                            lab_Date8.Text = data.date8;
                            data.qrcode8 = data.qrcode;
                            lab_QRCode8.Text = data.qrcode8;
                            data.rpmMix8 = data.rpmMix;
                            lab_rpmMix8.Text = data.rpmMix8;
                            data.total8 = data.total;
                            lab_totaltime8.Text = data.total8;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock8 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 9:
                            data.AGPasteType9 = data.AGPasteType;
                            lab_AGPasteType9.Text = data.AGPasteType9;
                            data.AGLotNo9 = data.AGLotNo;
                            lab_AGLotNo9.Text = data.AGLotNo9;
                            data.date9 = data.date;
                            lab_Date9.Text = data.date9;
                            data.qrcode9 = data.qrcode;
                            lab_QRCode9.Text = data.qrcode9;
                            data.rpmMix9 = data.rpmMix;
                            lab_rpmMix9.Text = data.rpmMix9;
                            data.total9 = data.total;
                            lab_totaltime9.Text = data.total9;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock9 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 10:
                            data.AGPasteType10 = data.AGPasteType;
                            lab_AGPasteType10.Text = data.AGPasteType10;
                            data.AGLotNo10 = data.AGLotNo;
                            lab_AGLotNo10.Text = data.AGLotNo10;
                            data.date10 = data.date;
                            lab_Date10.Text = data.date10;
                            data.qrcode10 = data.qrcode;
                            lab_QRCode10.Text = data.qrcode10;
                            data.rpmMix10 = data.rpmMix;
                            lab_rpmMix10.Text = data.rpmMix10;
                            data.total10 = data.total;
                            lab_totaltime10.Text = data.total10;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock10 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 11:
                            data.AGPasteType11 = data.AGPasteType;
                            lab_AGPasteType11.Text = data.AGPasteType11;
                            data.AGLotNo11 = data.AGLotNo;
                            lab_AGLotNo11.Text = data.AGLotNo11;
                            data.date11 = data.date;
                            lab_Date11.Text = data.date11;
                            data.qrcode11 = data.qrcode;
                            lab_QRCode11.Text = data.qrcode11;
                            data.rpmMix11 = data.rpmMix;
                            lab_rpmMix11.Text = data.rpmMix11;
                            data.total11 = data.total;
                            lab_totaltime11.Text = data.total11;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock11 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 12:
                            data.AGPasteType12 = data.AGPasteType;
                            lab_AGPasteType12.Text = data.AGPasteType12;
                            data.AGLotNo12 = data.AGLotNo;
                            lab_AGLotNo12.Text = data.AGLotNo12;
                            data.date12 = data.date;
                            lab_Date12.Text = data.date12;
                            data.qrcode12 = data.qrcode;
                            lab_QRCode12.Text = data.qrcode12;
                            data.rpmMix12 = data.rpmMix;
                            lab_rpmMix12.Text = data.rpmMix12;
                            data.total12 = data.total;
                            lab_totaltime12.Text = data.total12;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock12 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 13:
                            data.AGPasteType13 = data.AGPasteType;
                            lab_AGPasteType13.Text = data.AGPasteType13;
                            data.AGLotNo13 = data.AGLotNo;
                            lab_AGLotNo13.Text = data.AGLotNo13;
                            data.date13 = data.date;
                            lab_Date13.Text = data.date13;
                            data.qrcode13 = data.qrcode;
                            lab_QRCode13.Text = data.qrcode13;
                            data.rpmMix13 = data.rpmMix;
                            lab_rpmMix13.Text = data.rpmMix13;
                            data.total13 = data.total;
                            lab_totaltime13.Text = data.total13;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock13 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 14:
                            data.AGPasteType14 = data.AGPasteType;
                            lab_AGPasteType14.Text = data.AGPasteType14;
                            data.AGLotNo14 = data.AGLotNo;
                            lab_AGLotNo14.Text = data.AGLotNo14;
                            data.date14 = data.date;
                            lab_Date14.Text = data.date14;
                            data.qrcode14 = data.qrcode;
                            lab_QRCode14.Text = data.qrcode14;
                            data.rpmMix14 = data.rpmMix;
                            lab_rpmMix14.Text = data.rpmMix14;
                            data.total14 = data.total;
                            lab_totaltime14.Text = data.total14;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock14 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 15:
                            data.AGPasteType15 = data.AGPasteType;
                            lab_AGPasteType15.Text = data.AGPasteType15;
                            data.AGLotNo15 = data.AGLotNo;
                            lab_AGLotNo15.Text = data.AGLotNo15;
                            data.date15 = data.date;
                            lab_Date15.Text = data.date15;
                            data.qrcode15 = data.qrcode;
                            lab_QRCode15.Text = data.qrcode15;
                            data.rpmMix15 = data.rpmMix;
                            lab_rpmMix15.Text = data.rpmMix15;
                            data.total15 = data.total;
                            lab_totaltime15.Text = data.total15;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock15 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 16:
                            data.AGPasteType16 = data.AGPasteType;
                            lab_AGPasteType16.Text = data.AGPasteType16;
                            data.AGLotNo16 = data.AGLotNo;
                            lab_AGLotNo16.Text = data.AGLotNo16;
                            data.date16 = data.date;
                            lab_Date16.Text = data.date16;
                            data.qrcode16 = data.qrcode;
                            lab_QRCode16.Text = data.qrcode16;
                            data.rpmMix16 = data.rpmMix;
                            lab_rpmMix16.Text = data.rpmMix16;
                            data.total16 = data.total;
                            lab_totaltime16.Text = data.total16;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock16 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 17:
                            data.AGPasteType17 = data.AGPasteType;
                            lab_AGPasteType17.Text = data.AGPasteType17;
                            data.AGLotNo17 = data.AGLotNo;
                            lab_AGLotNo17.Text = data.AGLotNo17;
                            data.date17 = data.date;
                            lab_Date17.Text = data.date17;
                            data.qrcode17 = data.qrcode;
                            lab_QRCode17.Text = data.qrcode17;
                            data.rpmMix17 = data.rpmMix;
                            lab_rpmMix17.Text = data.rpmMix17;
                            data.total17 = data.total;
                            lab_totaltime17.Text = data.total17;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock17 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 18:
                            data.AGPasteType18 = data.AGPasteType;
                            lab_AGPasteType18.Text = data.AGPasteType18;
                            data.AGLotNo18 = data.AGLotNo;
                            lab_AGLotNo18.Text = data.AGLotNo18;
                            data.date18 = data.date;
                            lab_Date18.Text = data.date18;
                            data.qrcode18 = data.qrcode;
                            lab_QRCode18.Text = data.qrcode18;
                            data.rpmMix18 = data.rpmMix;
                            lab_rpmMix18.Text = data.rpmMix18;
                            data.total18 = data.total;
                            lab_totaltime18.Text = data.total18;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock18 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 19:
                            data.AGPasteType19 = data.AGPasteType;
                            lab_AGPasteType19.Text = data.AGPasteType19;
                            data.AGLotNo19 = data.AGLotNo;
                            lab_AGLotNo19.Text = data.AGLotNo19;
                            data.date19 = data.date;
                            lab_Date19.Text = data.date19;
                            data.qrcode19 = data.qrcode;
                            lab_QRCode19.Text = data.qrcode19;
                            data.rpmMix19 = data.rpmMix;
                            lab_rpmMix19.Text = data.rpmMix19;
                            data.total19 = data.total;
                            lab_totaltime19.Text = data.total19;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock19 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 20:
                            data.AGPasteType20 = data.AGPasteType;
                            lab_AGPasteType20.Text = data.AGPasteType20;
                            data.AGLotNo20 = data.AGLotNo;
                            lab_AGLotNo20.Text = data.AGLotNo20;
                            data.date20 = data.date;
                            lab_Date20.Text = data.date20;
                            data.qrcode20 = data.qrcode;
                            lab_QRCode20.Text = data.qrcode20;
                            data.rpmMix20 = data.rpmMix;
                            lab_rpmMix20.Text = data.rpmMix20;
                            data.total20 = data.total;
                            lab_totaltime20.Text = data.total20;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock20 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 21:
                            data.AGPasteType21 = data.AGPasteType;
                            lab_AGPasteType21.Text = data.AGPasteType21;
                            data.AGLotNo21 = data.AGLotNo;
                            lab_AGLotNo21.Text = data.AGLotNo21;
                            data.date21 = data.date;
                            lab_Date21.Text = data.date21;
                            data.qrcode21 = data.qrcode;
                            lab_QRCode21.Text = data.qrcode21;
                            data.rpmMix21 = data.rpmMix;
                            lab_rpmMix21.Text = data.rpmMix21;
                            data.total21 = data.total;
                            lab_totaltime21.Text = data.total21;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock21 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 22:
                            data.AGPasteType22 = data.AGPasteType;
                            lab_AGPasteType22.Text = data.AGPasteType22;
                            data.AGLotNo22 = data.AGLotNo;
                            lab_AGLotNo22.Text = data.AGLotNo22;
                            data.date22 = data.date;
                            lab_Date22.Text = data.date22;
                            data.qrcode22 = data.qrcode;
                            lab_QRCode22.Text = data.qrcode22;
                            data.rpmMix22 = data.rpmMix;
                            lab_rpmMix22.Text = data.rpmMix22;
                            data.total22 = data.total;
                            lab_totaltime22.Text = data.total22;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock22 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 23:
                            data.AGPasteType23 = data.AGPasteType;
                            lab_AGPasteType23.Text = data.AGPasteType23;
                            data.AGLotNo23 = data.AGLotNo;
                            lab_AGLotNo23.Text = data.AGLotNo23;
                            data.date23 = data.date;
                            lab_Date23.Text = data.date23;
                            data.qrcode23 = data.qrcode;
                            lab_QRCode23.Text = data.qrcode23;
                            data.rpmMix23 = data.rpmMix;
                            lab_rpmMix23.Text = data.rpmMix23;
                            data.total23 = data.total;
                            lab_totaltime23.Text = data.total23;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock23 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 24:
                            data.AGPasteType24 = data.AGPasteType;
                            lab_AGPasteType24.Text = data.AGPasteType24;
                            data.AGLotNo24 = data.AGLotNo;
                            lab_AGLotNo24.Text = data.AGLotNo24;
                            data.date24 = data.date;
                            lab_Date24.Text = data.date24;
                            data.qrcode24 = data.qrcode;
                            lab_QRCode24.Text = data.qrcode24;
                            data.rpmMix24 = data.rpmMix;
                            lab_rpmMix24.Text = data.rpmMix24;
                            data.total24 = data.total;
                            lab_totaltime24.Text = data.total24;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock24 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 25:
                            data.AGPasteType25 = data.AGPasteType;
                            lab_AGPasteType25.Text = data.AGPasteType25;
                            data.AGLotNo25 = data.AGLotNo;
                            lab_AGLotNo25.Text = data.AGLotNo25;
                            data.date25 = data.date;
                            lab_Date25.Text = data.date25;
                            data.qrcode25 = data.qrcode;
                            lab_QRCode25.Text = data.qrcode25;
                            data.rpmMix25 = data.rpmMix;
                            lab_rpmMix25.Text = data.rpmMix25;
                            data.total25 = data.total;
                            lab_totaltime25.Text = data.total25;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock25 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 26:
                            data.AGPasteType26 = data.AGPasteType;
                            lab_AGPasteType26.Text = data.AGPasteType26;
                            data.AGLotNo26 = data.AGLotNo;
                            lab_AGLotNo26.Text = data.AGLotNo26;
                            data.date26 = data.date;
                            lab_Date26.Text = data.date26;
                            data.qrcode26 = data.qrcode;
                            lab_QRCode26.Text = data.qrcode26;
                            data.rpmMix26 = data.rpmMix;
                            lab_rpmMix26.Text = data.rpmMix26;
                            data.total26 = data.total;
                            lab_totaltime26.Text = data.total26;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock26 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 27:
                            data.AGPasteType27 = data.AGPasteType;
                            lab_AGPasteType27.Text = data.AGPasteType27;
                            data.AGLotNo27 = data.AGLotNo;
                            lab_AGLotNo27.Text = data.AGLotNo27;
                            data.date27 = data.date;
                            lab_Date27.Text = data.date27;
                            data.qrcode27 = data.qrcode;
                            lab_QRCode27.Text = data.qrcode27;
                            data.rpmMix27 = data.rpmMix;
                            lab_rpmMix27.Text = data.rpmMix27;
                            data.total27 = data.total;
                            lab_totaltime27.Text = data.total27;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock27 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 28:
                            data.AGPasteType28 = data.AGPasteType;
                            lab_AGPasteType28.Text = data.AGPasteType28;
                            data.AGLotNo28 = data.AGLotNo;
                            lab_AGLotNo28.Text = data.AGLotNo28;
                            data.date28 = data.date;
                            lab_Date28.Text = data.date28;
                            data.qrcode28 = data.qrcode;
                            lab_QRCode28.Text = data.qrcode28;
                            data.rpmMix28 = data.rpmMix;
                            lab_rpmMix28.Text = data.rpmMix28;
                            data.total28 = data.total;
                            lab_totaltime28.Text = data.total28;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock28 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 29:
                            data.AGPasteType29 = data.AGPasteType;
                            lab_AGPasteType29.Text = data.AGPasteType29;
                            data.AGLotNo29 = data.AGLotNo;
                            lab_AGLotNo29.Text = data.AGLotNo29;
                            data.date29 = data.date;
                            lab_Date29.Text = data.date29;
                            data.qrcode29 = data.qrcode;
                            lab_QRCode29.Text = data.qrcode29;
                            data.rpmMix29 = data.rpmMix;
                            lab_rpmMix29.Text = data.rpmMix29;
                            data.total29 = data.total;
                            lab_totaltime29.Text = data.total29;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock29 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                        case 30:
                            data.AGPasteType30 = data.AGPasteType;
                            lab_AGPasteType30.Text = data.AGPasteType30;
                            data.AGLotNo30 = data.AGLotNo;
                            lab_AGLotNo30.Text = data.AGLotNo30;
                            data.date30 = data.date;
                            lab_Date30.Text = data.date30;
                            data.qrcode30 = data.qrcode;
                            lab_QRCode30.Text = data.qrcode30;
                            data.rpmMix30 = data.rpmMix;
                            lab_rpmMix30.Text = data.rpmMix30;
                            data.total30 = data.total;
                            lab_totaltime30.Text = data.total30;
                            txt_TimeNewOut.Text = data.TransactionDate;
                            data.Stock30 = IDMAT.Trim();
                            txt_QRinput.Clear();
                            break;
                    }
                }
                else
                {
                    g.SaveErrLog("SerialPort1 Connected Error [" + lbcomportChk.Text + "]");
                    MessageBox.Show("การเชื่อมต่อมีปัญหา กรุณาตรวจสอบ COM Port (PC & Arduino) [" + lbcomportChk.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                IDMAT = "";
            }
        }

        private void txt_OPinput_KeyPress(object sender, KeyPressEventArgs e)
        {
            TextBox tbx = (TextBox)sender;
            if (Convert.ToInt32(e.KeyChar) == 13)
            {
                if (!string.IsNullOrEmpty(ScanInput) && lab_QRCode1.Text != "")
                {
                    if (tbx.TextLength >= 4)
                    {
                        using (SqlConnection con = new SqlConnection(Properties.Settings.Default.APCSProDBConnectionString))
                        {
                            try
                            {
                                con.Open();
                            }
                            catch (Exception ex)
                            {
                                g.SaveErrLog("[CONNECTION ERROR] " + ex.Message);
                                MessageBox.Show("[CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                return;
                            }
                            string str = "SELECT emp_num FROM [APCSProDB].[man].[users] WHERE emp_code1 = @OPNo";
                            using (SqlCommand cmd = new SqlCommand(str, con))
                            {
                                cmd.Parameters.Add("@OPNo", SqlDbType.VarChar).Value = txt_OPinput.Text;
                                SqlDataReader rd = cmd.ExecuteReader();

                                if (rd.Read())
                                {
                                    data.opidinput = rd.GetValue(0).ToString();
                                    lab_OpNo.Text = data.opidinput;
                                    g.SaveLog(Properties.Settings.Default.MCNo + " INPUT OP NO [" + data.opidinput + "]");
                                    // The Start handler selects manual tracking when USB is disabled.
                                    pic_StartMix.Enabled = true;
                                    WriteSerialPort(serialPort1, Properties.Settings.Default.USBPort1, "9", "1", "4");
                                }
                                else
                                {
                                    g.SaveErrLog("GET OPNO ERROR [" + tbx.Text + "]");
                                    MessageBox.Show("OPNo ไม่ถูกต้อง หรือไม่พบ OPNo นี้ในระบบ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    tbx.Text = "";
                                    txt_OPinput.Text = "";
                                    lab_OpNo.Text = "";
                                    txt_OPinput.Clear();
                                    txt_OPinput.Select();
                                    return;
                                }
                            }
                        }
                    }
                    else
                    {
                        g.SaveErrLog("GET OPNO ERROR [" + tbx.Text + "]");
                        MessageBox.Show("OPNo ไม่ถูกต้อง หรือไม่พบ OPNo นี้ในระบบ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        tbx.Text = "";
                        txt_OPinput.Text = "";
                        lab_OpNo.Text = "";
                        txt_OPinput.Select();
                        txt_OPinput.Clear();
                        return;
                    }
                }
                else
                {
                    g.SaveErrLog("SCAN OPNO ERROR [" + tbx.TextLength.ToString() + "]");
                    MessageBox.Show("SCAN OPNO ERROR ยังไม่ได้ SCAN AG PASTE หรือ SCAN AG PASTE ไม่ถูกต้อง กรุณาตรวจสอบใหม่อีกครั้ง [" + tbx.TextLength.ToString() + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    tbx.Text = "";
                    txt_OPinput.Text = "";
                    lab_OpNo.Text = "";
                    txt_OPinput.Select();
                    txt_OPinput.Clear();
                    return;
                }
            }
        }

        private void pic_StartMix_Click(object sender, EventArgs e)
        {
            // Manual tracking never enters the production database path.
            if (IsPortDisabled(Properties.Settings.Default.USBPort1))
            {
                StartManualMix(false);
                return;
            }

            pic_StartMix.Enabled = false;
            pic_StartMix.Image = Properties.Resources.StartGray;
            pic_StartMix.Image = Properties.Resources.StartGreen;
            txt_starttimemix.BackColor = Color.PaleGreen;
            txt_OPinput.Enabled = false;
            txt_QRinput.Enabled = false;
            btn_clearall.Enabled = false;
            txt_QRinput.Text = "";
            txt_QRinput.Text = "";
            ProgressBar1.Value = 0;

            data.StartTime = DateTime.Now;
            txt_starttimemix.Text = data.StartTime.ToString();

            if (data.total == "15")
            {
                DateTime x15min = data.StartTime.AddMinutes(15);
                data.FinishTime = x15min;
                counter = 900;
                txt_finishtimemix.Text = data.FinishTime.ToString();
                timer1.Start();
                g.SaveLog(Properties.Settings.Default.MCNo + " START MIX [" + data.StartTime + "]");
                WriteSerialPort(serialPort1, Properties.Settings.Default.USBPort1, "8", "3", "7", "5", "0");
            }
            else
            {
                DateTime x60min = data.StartTime.AddHours(1);

                data.FinishTime = x60min;
                counter = 3600;
                txt_finishtimemix.Text = data.FinishTime.ToString();
                timer1.Start();
                g.SaveLog(Properties.Settings.Default.MCNo + " START MIX [" + data.StartTime + "]");
                WriteSerialPort(serialPort1, Properties.Settings.Default.USBPort1, "8", "3", "7", "5", "0");
            }

            using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
            {

                con.Open();
                try
                {
                    for (int i = 0; i < qrLoopCount; i++)
                    {
                        string str = "INSERT INTO [DBx].[MAT].[MixAGPaste] ([MixMCNo],[Date],[AGPasteType],[AGPasteLotNo],[QRCode],[RPMMixing],[OPNoStart],[StartTimeMix],[FinishTimeMix],[TotalTime]) VALUES" +
                        "(@MixMCNo, @Date, @AGPasteType, @AGPasteLotNo, @QRCode, @RPMMixing, @OPNoStart, @StartTimeMix, @FinishTimeMix, @TotalTime)";

                        string str1 = "INSERT INTO [DBx].[MAT].[__Transaction] ([StockItemID],[UserID],[TransactionType],[Quantity],[TransactionDate],[Comments],[Location]) VALUES " +
                        "(@StockItemID,@UserID,@TransactionType,@Quantity,@TransactionDate,@Comments,@Location)";

                        string str2 = "INSERT INTO [DBx].[MAT].[__Transaction] ([StockItemID],[UserID],[TransactionType],[Quantity],[TransactionDate],[Comments],[Location]) VALUES " +
                        "(@StockItemID,@UserID,@TransactionType,@Quantity,@TransactionDate,@Comments,@Location)";

                        using (SqlCommand cmd = new SqlCommand(str, con))
                        {
                            using (SqlCommand cmd1 = new SqlCommand(str1, con))
                            {
                                using (SqlCommand cmd2 = new SqlCommand(str2, con))
                                {
                                    switch (i + 1)
                                    {
                                        case 1:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date1.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType1.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo1.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode1.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock1;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock1;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                    break;
                                        case 2:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 3:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date3.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType3.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo3.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode3.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock3;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock3;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 4:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date4.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType4.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo4.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode4.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock4;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock4;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 5:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date5.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType5.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo5.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode5.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock5;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock5;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 6:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date6.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType6.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo6.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode6.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock6;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock6;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 7:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date7.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType7.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo7.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode7.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock7;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock7;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 8:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date8.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType8.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo8.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode8.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock8;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock8;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 9:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date9.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType9.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo9.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode9.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock9;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock9;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 10:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date10.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType10.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo10.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode10.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock10;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock10;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 11:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date11.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType11.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo11.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode11.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock11;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock11;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 12:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date12.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType12.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo12.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode12.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock12;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock12;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 13:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date13.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType13.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo13.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode13.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock13;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock13;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 14:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date14.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType14.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo14.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode14.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock14;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock14;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 15:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date15.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType15.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo15.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode15.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock15;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock15;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 16:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date16.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType16.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo16.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode16.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock16;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock16;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 17:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date17.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType17.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo17.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode17.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock17;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock17;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 18:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date18.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType18.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo18.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode18.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock18;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock18;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 19:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date19.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType19.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo19.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode19.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock19;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock19;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 20:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date20.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType20.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo20.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode20.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock20;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock20;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 21:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date21.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType21.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo21.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode21.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock21;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock21;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 22:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date22.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType22.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo22.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode22.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock22;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock22;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 23:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date23.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType23.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo23.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode23.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock23;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock23;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 24:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date24.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType24.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo24.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode24.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock24;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock24;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 25:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date25.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType25.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo25.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode25.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock25;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock25;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 26:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date26.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType26.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo26.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode26.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock26;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock26;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 27:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date27.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType27.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo27.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode27.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock27;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock27;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 28:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date28.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType28.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo28.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode28.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock28;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock28;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 29:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date29.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType29.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo29.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode29.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock29;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock29;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 30:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date30.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType30.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo30.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode30.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMix;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNo.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTime;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.total;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock30;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTime;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock30;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinput;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTime;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                    }
                                    cmd.ExecuteNonQuery();
                                    cmd1.ExecuteNonQuery();
                                    cmd2.ExecuteNonQuery();
                                }
                            }
                        }
                    }
                    timer1.Start();
                    data.progressbar = ProgressBar1.Value;
                    g.SaveLog(Properties.Settings.Default.MCNo + " START LOT");
                    g.WriteXML(Properties.Settings.Default.MCNo, data);
                }
                catch (Exception ex)
                {
                    g.SaveErrLog("[INSERT DATA CONNECTION ERROR] " + ex.Message);
                    MessageBox.Show("[INSERT DATA CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
        }

        private void pic_EndMix_Click(object sender, EventArgs e)
        {
            // Manual tracking never enters the production database path.
            if (manualFinish1.HasValue || IsPortDisabled(Properties.Settings.Default.USBPort1))
            {
                EndManualMix(false);
                return;
            }

            using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
            {
                try
                {
                    con.Open();
                }
                catch (Exception ex)
                {
                    g.SaveErrLog("[UPDATE DATA CONNECTION ERROR] " + ex.Message);
                    MessageBox.Show("[UPDATE DATA CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                data.EndTime = DateTime.Now;
                txt_EnxLotMixTime.Text = data.EndTime.ToString();

                    string str = "UPDATE [DBx].[MAT].[MixAGPaste] SET [OPNoEnd] = @OPNoEnd,[EndLot] = @EndLot,[InputMc] = @InputMc,[Remark] =@Remark WHERE MixMCNo = @MixMCNo and StartTimeMix = @StartTimeMix";
                    using (SqlCommand cmd = new SqlCommand(str, con))
                    {
                        cmd.Parameters.Clear();
                        cmd.Parameters.Add("@OPNoEnd", SqlDbType.VarChar).Value = data.opidinput;
                        cmd.Parameters.Add("@EndLot", SqlDbType.DateTime).Value = data.EndTime;
                        cmd.Parameters.Add("@InputMc", SqlDbType.VarChar).Value = DBNull.Value;
                        cmd.Parameters.Add("@Remark", SqlDbType.VarChar).Value = DBNull.Value;
                        cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNo;
                        cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTime;
                        try
                        {
                            cmd.ExecuteNonQuery();
                            countdown = 30; // number of seconds
                            timer3.Interval = 1000; // one second
                            timer3.Tick += timer3_Tick;
                            timer3.Start();
                            g.SaveLog(Properties.Settings.Default.MCNo + " END LOT");
                            txt_QRinput.Enabled = true;
                            txt_OPinput.Enabled = true;
                            txt_QRinput.Focus();
                            txt_QRinput.Select();
                            MessageBox.Show(" END MIX AG PASTE กรุณากด OK เพื่อทำการ MIX AG PASTE ใหม่ ", "COMPLETE", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            qrLoopCount = 0;
                            lab_Totallotinput.Text = "0";
                            pic_EndMix.Enabled = false;
                            clearAll();
                            WriteSerialPort(serialPort1, Properties.Settings.Default.USBPort1, "7", "9", "1", "3", "4");
                            string fdel = g.PathState + Properties.Settings.Default.MCNo + ".xml";
                            if (File.Exists(fdel)) File.Delete(fdel);


                            return;
                        }
                        catch (Exception ex)
                        {
                            g.SaveErrLog("[UPDATE DATA ERROR] " + ex.Message);
                            MessageBox.Show("[UPDATE DATA ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            return;
                        }
                    }
                
            }
        }

        private void txt_OPinput_Click(object sender, EventArgs e)
        {
            txt_OPinput.Text = "";
        }



        private void txt_QRinput_Click(object sender, EventArgs e)
        {
            txt_QRinput.Clear();
            txt_QRinput.Text = "";
        }

        private void MixProcess_FormClosing(object sender, FormClosingEventArgs e)
        {
            // Manual sessions are local only and must not be restored as production mixing.
            if (manualFinish1.HasValue) g.SaveLog("MANUAL SESSION CLOSED WITHOUT COMPLETION");
            if (manualFinish2.HasValue) g.SaveLog2("MANUAL SESSION CLOSED WITHOUT COMPLETION");
            if (!manualFinish1.HasValue && !string.IsNullOrEmpty(txt_starttimemix.Text) && !string.IsNullOrEmpty(txt_finishtimemix.Text))
            {
                g.WriteXML(Properties.Settings.Default.MCNo, data);
            }
            if (!manualFinish2.HasValue && !string.IsNullOrEmpty(txt_starttimemixp2.Text) && !string.IsNullOrEmpty(txt_finishtimemixp2.Text))
            {
                g.WriteXML2(Properties.Settings.Default.MCNop2, data);
            }
            g.SaveLog(Properties.Settings.Default.MCNo + " ***** PROGRAM CLOSED  *****");
            g.SaveLog2(Properties.Settings.Default.MCNop2 + " ***** PROGRAM CLOSED  *****");
        }

        private void ReadXML(string fname, object obj)
        {
            StreamReader rd = new StreamReader(fname);
            XmlSerializer xml = new XmlSerializer(obj.GetType());
            data = (data)xml.Deserialize(rd);
            rd.Close();
        }

        private void ReadXML2(string fname, object obj)
        {
            StreamReader rd = new StreamReader(fname);
            XmlSerializer xml = new XmlSerializer(obj.GetType());
            data = (data)xml.Deserialize(rd);
            rd.Close();
        }
        private void btn_clearall_Click(object sender, EventArgs e)
        {
            //clearAll();
        }

        private void btn_clearallp2_Click(object sender, EventArgs e)
        {
            //clearAllp2();
        }

        private void txt_QRinputp2_Click(object sender, EventArgs e)
        {
            txt_QRinputp2.Clear();
            txt_QRinputp2.Text = "";
        }

        private void txt_QRinputp2_KeyDown(object sender, KeyEventArgs e)
        {
            TextBox tbx = (TextBox)sender;
            if (e.KeyCode == Keys.Enter)
            {
                // Allow material lookup with the port disabled, without starting a mix.
                if (IsPortDisabled(Properties.Settings.Default.USBPort2) ||
                    (lbcomportChk2.Text == "Connected Port2" & lb_Mixlog02.Text != ""))
                {
                    if (qrLoopCountp2 < 30)
                    {
                        QRScan = txt_QRinputp2.Text;
                        ScanInput = QRScan.Substring(0).Trim('\r', '\n');
                        // if (ScanInput.Length == 25) 
                        //{
                        //    //data.AGPasteType1p2 = data.AGPasteTypep2;
                        //    data.AGPasteType1p2 = "CRM1033BT/36g";
                        //    lab_AGPasteType1p2.Text = data.AGPasteType1p2;
                        //    //data.AGLotNo1p2 = data.AGLotNop2;
                        //    data.AGLotNo1p2 = "5062260";
                        //    lab_AGLotNo1p2.Text = data.AGLotNo1p2;
                        //    //data.date1p2 = data.datep2;
                        //    data.date1p2 = DateTime.Now.ToString();
                        //    lab_Date1p2.Text = data.date1p2;
                        //    //data.qrcode1p2 = data.qrcodep2;
                        //    data.qrcode1p2 = "MDIN-20250711-00013-00006";
                        //    lab_QRCode1p2.Text = data.qrcode1p2;
                        //    data.rpmMixp2 = "480";
                        //    data.rpmMix1p2 = data.rpmMixp2;
                        //    lab_rpmMix1p2.Text = data.rpmMix1p2;
                        //    data.totalp2 = "15";
                        //    data.total1p2 = data.totalp2;
                        //    lab_totaltime1p2.Text = data.total1p2;
                        //    //txt_TimeNewOutp2.Text = data.TransactionDatep2;
                        //    txt_TimeNewOutp2.Text = DateTime.Now.ToString();
                        //    //data.Stock1p2 = IDMATp2.Trim();
                        //    data.Stock1p2 = "534330";
                        //    txt_QRinputp2.Clear();
                        //    qrLoopCountp2 = qrLoopCountp2 + 1;
                        //    data.qrLoopCountp2 = qrLoopCountp2;
                        //    return;
                        //}

                        if ((ScanInput.Length == 11 || ScanInput.Length == 12) & (ScanInput != lab_QRCode1.Text & ScanInput != lab_QRCode2.Text & ScanInput != lab_QRCode3.Text & ScanInput != lab_QRCode4.Text &
                            ScanInput != lab_QRCode5.Text & ScanInput != lab_QRCode6.Text & ScanInput != lab_QRCode7.Text & ScanInput != lab_QRCode8.Text & ScanInput != lab_QRCode9p2.Text &
                            ScanInput != lab_QRCode10.Text & ScanInput != lab_QRCode11.Text & ScanInput != lab_QRCode12.Text & ScanInput != lab_QRCode13.Text & ScanInput != lab_QRCode14.Text &
                            ScanInput != lab_QRCode15.Text & ScanInput != lab_QRCode16.Text & ScanInput != lab_QRCode17.Text & ScanInput != lab_QRCode18.Text & ScanInput != lab_QRCode19.Text &
                            ScanInput != lab_QRCode20.Text & ScanInput != lab_QRCode21.Text & ScanInput != lab_QRCode22.Text & ScanInput != lab_QRCode23.Text & ScanInput != lab_QRCode24.Text &
                            ScanInput != lab_QRCode25.Text & ScanInput != lab_QRCode26.Text & ScanInput != lab_QRCode27.Text & ScanInput != lab_QRCode28.Text & ScanInput != lab_QRCode29.Text & ScanInput != lab_QRCode30.Text
                            & ScanInput != lab_QRCode1p2.Text & ScanInput != lab_QRCode2p2.Text & ScanInput != lab_QRCode3p2.Text & ScanInput != lab_QRCode4p2.Text &
                            ScanInput != lab_QRCode5p2.Text & ScanInput != lab_QRCode6p2.Text & ScanInput != lab_QRCode7p2.Text & ScanInput != lab_QRCode8p2.Text & ScanInput != lab_QRCode9p2.Text &
                            ScanInput != lab_QRCode10p2.Text & ScanInput != lab_QRCode11p2.Text & ScanInput != lab_QRCode12p2.Text & ScanInput != lab_QRCode13p2.Text & ScanInput != lab_QRCode14p2.Text &
                            ScanInput != lab_QRCode15p2.Text & ScanInput != lab_QRCode16p2.Text & ScanInput != lab_QRCode17p2.Text & ScanInput != lab_QRCode18p2.Text & ScanInput != lab_QRCode19p2.Text &
                            ScanInput != lab_QRCode20p2.Text & ScanInput != lab_QRCode21p2.Text & ScanInput != lab_QRCode22p2.Text & ScanInput != lab_QRCode23p2.Text & ScanInput != lab_QRCode24p2.Text &
                            ScanInput != lab_QRCode25p2.Text & ScanInput != lab_QRCode26p2.Text & ScanInput != lab_QRCode27p2.Text & ScanInput != lab_QRCode28p2.Text & ScanInput != lab_QRCode29p2.Text & ScanInput != lab_QRCode30p2.Text))
                        {
                            qrLoopCountp2 = qrLoopCountp2 + 1;
                            data.qrLoopCountp2 = qrLoopCountp2;
                            lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                            QRCode = ScanInput;
                            if (ScanInput.Length == 12)
                            {
                                QRCode.Trim();
                                using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
                                {

                                    string strrr = "SELECT [ID],[MaterialModel],[MakerLotNo] FROM [DBx].[MAT].[StockItem] WHERE QRCode = @QRCode";
                                    using (SqlCommand cmd = new SqlCommand(strrr, con))
                                    {
                                        con.Open();
                                        cmd.Parameters.Clear();
                                        cmd.Parameters.Add("QRCode", SqlDbType.VarChar).Value = ScanInput;
                                        using (SqlDataReader rd = cmd.ExecuteReader())
                                        {
                                            if (rd.HasRows)
                                            {
                                                DataTable dt = new DataTable();
                                                dt.Load(rd);
                                                IDMATp2 = (dt.Rows[0]["ID"].ToString()).ToString();
                                            }
                                        }
                                        con.Close();
                                    }
                                }
                            }
                            else if (ScanInput.Length == 6)
                            {
                                IDMATp2 = QRCode.Substring(0, 6).Trim();
                            }
  
                            else
                            {
                                IDMATp2 = QRCode.Substring(4, 6).Trim();
                            }

                            using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
                            {
                                try
                                {
                                    con.Open();
                                }
                                catch (Exception ex)
                                {
                                    g.SaveErrLog2("[CONNECTION ERROR] " + ex.Message);
                                    MessageBox.Show("[CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    return;
                                }

                                string str1 = "SELECT [TransactionDate] FROM [DBx].[MAT].[Transaction] WHERE TransactionType = 'New Out' and StockItemID = " + IDMATp2;
                                using (SqlCommand cmd = new SqlCommand(str1, con))
                                {
                                    SqlDataReader reader = cmd.ExecuteReader();
                                    if (reader.HasRows)
                                    {
                                        DataTable dt = new DataTable();
                                        dt.Load(reader);
                                        data.TransactionDatep2 = (dt.Rows[0]["TransactionDate"].ToString()).ToString();

                                    }
                                    else
                                    {
                                        g.SaveErrLog2("GET TransactionDate ERROR [" + tbx.Text + "]");
                                        //MessageBox.Show("การนำหลอดเก็บสารออกไม่ถูกต้อง หรือไม่พบข้อมูลการนำออกของหลอดเก็บสารนี้ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                        MessageBox.Show("Incorrect removal of the storage tube or no removal information of this storage tube is found.(Call SYSTEM 2648 check transaction data.) [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                        qrLoopCountp2 = qrLoopCountp2 - 1;
                                        lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                                        txt_QRinputp2.Clear();
                                        return;
                                    }
                                }
                                DateTime DTN = DateTime.Now;
                                DateTime DTTransactionDate = DateTime.Parse(data.TransactionDatep2);
                                TimeSpan TS = DTN - DTTransactionDate;
                                string Transacdate, TransacHour;
                                Transacdate = TS.Days.ToString();
                                TransacHour = TS.Hours.ToString();
                                int dtTransacdate = Int32.Parse(Transacdate);
                                int hrTransacHour = Int32.Parse(TransacHour);
                                if (hrTransacHour < 3 && dtTransacdate < 1)
                                {
                                    g.SaveErrLog2("GET TransactionDate ERROR 3 Hr. [" + tbx.Text + "]");
                                    //MessageBox.Show("ไม่สามารถ INPUT ได้ เนื่องจากการนำหลอดเก็บสารออกมาพักไว้ < 3 Hr. ไม่ตรงตามเงื่อนไข กรุณาพักสารไว้รอและ Input ใหม่ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    MessageBox.Show("Unable to INPUT due to the removal of the tube to let it rest < 3 Hrs. Do not meet the condition. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    qrLoopCountp2 = qrLoopCountp2 - 1;
                                    lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                                    txt_QRinputp2.Clear();
                                    return;
                                }
                                else
                                {

                                    string str = "SELECT [MaterialModel],[MakerLotNo] FROM [DBx].[MAT].[StockItem] WHERE ID = " + IDMATp2;
                                    using (SqlCommand cmd = new SqlCommand(str, con))
                                    {
                                        SqlDataReader reader = cmd.ExecuteReader();
                                        if (reader.HasRows)
                                        {
                                            DataTable dt = new DataTable();
                                            dt.Load(reader);
                                            data.AGLotNop2 = (dt.Rows[0]["MakerLotNo"].ToString()).ToString();
                                            data.AGPasteTypep2 = (dt.Rows[0]["MaterialModel"].ToString()).ToString();
                                            data.datep2 = DateTime.Now.ToString("yyyy-MM-dd");
                                            data.qrcodep2 = QRCode;
                                            if (ScanInput.Length == 12)
                                            {
                                                data.qrcodep2 = ScanInput;
                                            }
                                            else if (ScanInput.Length == 6)
                                            {
                                                data.qrcodep2 = "MAT," + QRCode.Substring(0, 6).Trim() + ".";
                                            }
                                            else
                                            {
                                                data.qrcodep2 = "MAT," + QRCode.Substring(4, 6).Trim() + ".";
                                            }
                                            data.rpmMixp2 = "480";
                                            data.totalmin15p2 = "15"; // STD.ตั้งไว้ 5 +- 10 นาที ใช้ 15 นาที
                                            data.totalmin60p2 = "60"; // STD.ตั้งไว้ 60 +- 70 นาที ใช้ 60 นาที


                                            if (data.AGPasteTypep2 != "CRM-1083L/10G" && data.AGPasteTypep2 != "CRM-1083L/5G")
                                            {
                                                data.totalp2 = data.totalmin15p2;
                                            }
                                            else
                                            {
                                                data.totalp2 = data.totalmin60p2;
                                            }
                                            if (qrLoopCountp2 > 1 && data.totalp2 != lab_totaltime1p2.Text)
                                            {
                                                g.SaveErrLog2("GET MaterialModel ERROR [" + tbx.Text + "]");
                                                //MessageBox.Show("MaterialModel ไม่ถูกต้อง หรือไม่ใช่ MaterialModel กลุ่มเดียวกัน  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                                MessageBox.Show("MaterialModel is incorrect or not the MaterialModel group. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                                qrLoopCountp2 = qrLoopCountp2 - 1;
                                                lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                                                txt_QRinputp2.Clear();
                                                return;
                                            }

                                        }
                                        else
                                        {
                                            g.SaveErrLog2("GET MaterialModel ERROR [" + tbx.Text + "]");
                                            //MessageBox.Show("MaterialModel ไม่ถูกต้อง หรือไม่พบข้อมูล MaterialModel นี้ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("MaterialModel is invalid or this MaterialModel information is not found. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCountp2 = qrLoopCountp2 - 1;
                                            lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                                            txt_QRinputp2.Clear();
                                            return;
                                        }
                                    }
                                    if (hrTransacHour > 5 || dtTransacdate > 0)
                                    {
                                        if (data.totalp2 == "15" && dtTransacdate > 2)
                                        {
                                            g.SaveErrLog2("Input MaterialModel Error [" + tbx.Text + "]");
                                            //MessageBox.Show("MaterialModel หมดอายุการใช้งานเนื่องจากเกิน STD. 2 วัน  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("MaterialModel Expires due to exceeding STD. 2 Days  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCountp2 = qrLoopCountp2 - 1;
                                            lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                                            txt_QRinputp2.Clear();
                                            return;
                                        }
                                        else if (data.totalp2 == "60" && dtTransacdate > 4)
                                        {
                                            g.SaveErrLog2("Input MaterialModel Error [" + tbx.Text + "]");
                                            //MessageBox.Show("MaterialModel หมดอายุการใช้งานเนื่องจากเกิน STD. 4 วัน  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("MaterialModel Expires due to exceeding STD. 4 Days  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCountp2 = qrLoopCountp2 - 1;
                                            lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                                            txt_QRinputp2.Clear();
                                            return;
                                        }
                                        else
                                        {
                                            g.SaveErrLog2("GET TransactionDate ERROR 3 Hr. [" + tbx.Text + "]");
                                            //MessageBox.Show("ไม่สามารถ INPUT ได้ เนื่องจากการนำหลอดเก็บสารออกมาพักไว้ > 5 Hr. ไม่ตรงตามเงื่อนไข กรุณาติดต่อ QC [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            MessageBox.Show("Unable to INPUT due to the removal of the storage tube and resting > 5 Hrs. Do not meet the condition, Please contact QC. [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            qrLoopCountp2 = qrLoopCountp2 - 1;
                                            lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                                            txt_QRinputp2.Clear();
                                            return;
                                        }
                                    }
                                    else
                                    {
                                        g.SaveLog2("INPUT [" + tbx.Text + "]");
                                    }
                                }
                                con.Close();
                            }
                        }
                        else
                        {
                            //g.SaveErrLog2("SCAN ERROR กรุณาตรวจสอบ QRCode / INPUT QRCode [" + tbx.Text + "]");
                            //MessageBox.Show("SCAN ERROR กรุณาตรวจสอบ QRCode / INPUT QRCode [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            g.SaveErrLog2("SCAN ERROR Please check QRCode / INPUT QRCode [" + tbx.Text + "]");
                            MessageBox.Show("SCAN ERROR Please check QRCode / INPUT QRCode [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txt_QRinputp2.Text = "";
                            txt_QRinputp2.Focus();
                            return;
                        }
                    }
                    else
                    {
                        //g.SaveErrLog2("SCAN ERROR กรุณาตรวจสอบจำนวน INPUT มากกว่า 30  [" + tbx.Text + "]");
                        //MessageBox.Show("SCAN ERROR กรุณาตรวจสอบจำนวน INPUT มากกว่า 30  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        g.SaveErrLog2("SCAN ERROR กรุณาตรวจสอบจำนวน INPUT มากกว่า 30  [" + tbx.Text + "]");
                        MessageBox.Show("SCAN ERROR PLEASE CHECK THE NUMBER OF INPUT MORE THAN 30  [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error); lab_Totallotinputp2.Text = qrLoopCountp2.ToString();
                        txt_QRinputp2.Clear();
                        return;
                    }

                    g.SaveLog2(Properties.Settings.Default.MCNop2 + " INPUT LOT [" + txt_QRinput.Text.Trim() + "]");

                    if (!string.IsNullOrEmpty(txt_QRinputp2.Text))
                    {
                        txt_QRinputp2.Select();
                    }
                    else
                    {
                        clearAll();
                        txt_QRinputp2.Select();
                    }
                    switch (qrLoopCountp2)
                    {
                        case 1:
                            data.AGPasteType1p2 = data.AGPasteTypep2;
                            lab_AGPasteType1p2.Text = data.AGPasteType1p2;
                            data.AGLotNo1p2 = data.AGLotNop2;
                            lab_AGLotNo1p2.Text = data.AGLotNo1p2;
                            data.date1p2 = data.datep2;
                            lab_Date1p2.Text = data.date1p2;
                            data.qrcode1p2 = data.qrcodep2;
                            lab_QRCode1p2.Text = data.qrcode1p2;
                            data.rpmMix1p2 = data.rpmMixp2;
                            lab_rpmMix1p2.Text = data.rpmMix1p2;
                            data.total1p2 = data.totalp2;
                            lab_totaltime1p2.Text = data.total1p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock1p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();

                            break;
                        case 2:
                            data.AGPasteType2p2 = data.AGPasteTypep2;
                            lab_AGPasteType2p2.Text = data.AGPasteType2p2;
                            data.AGLotNo2p2 = data.AGLotNop2;
                            lab_AGLotNo2p2.Text = data.AGLotNo2p2;
                            data.date2p2 = data.datep2;
                            lab_Date2p2.Text = data.date2p2;
                            data.qrcode2p2 = data.qrcodep2;
                            lab_QRCode2p2.Text = data.qrcode2p2;
                            data.rpmMix2p2 = data.rpmMixp2;
                            lab_rpmMix2p2.Text = data.rpmMix2p2;
                            data.total2p2 = data.totalp2;
                            lab_totaltime2p2.Text = data.total2p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock2p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 3:
                            data.AGPasteType3p2 = data.AGPasteTypep2;
                            lab_AGPasteType3p2.Text = data.AGPasteType3p2;
                            data.AGLotNo3p2 = data.AGLotNop2;
                            lab_AGLotNo3p2.Text = data.AGLotNo3p2;
                            data.date3p2 = data.datep2;
                            lab_Date3p2.Text = data.date3p2;
                            data.qrcode3p2 = data.qrcodep2;
                            lab_QRCode3p2.Text = data.qrcode3p2;
                            data.rpmMix3p2 = data.rpmMixp2;
                            lab_rpmMix3p2.Text = data.rpmMix3p2;
                            data.total3p2 = data.totalp2;
                            lab_totaltime3p2.Text = data.total3p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock3p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 4:
                            data.AGPasteType4p2 = data.AGPasteTypep2;
                            lab_AGPasteType4p2.Text = data.AGPasteType4p2;
                            data.AGLotNo4p2 = data.AGLotNop2;
                            lab_AGLotNo4p2.Text = data.AGLotNo4p2;
                            data.date4p2 = data.datep2;
                            lab_Date4p2.Text = data.date4p2;
                            data.qrcode4p2 = data.qrcodep2;
                            lab_QRCode4p2.Text = data.qrcode4p2;
                            data.rpmMix4p2 = data.rpmMixp2;
                            lab_rpmMix4p2.Text = data.rpmMix4p2;
                            data.total4p2 = data.totalp2;
                            lab_totaltime4p2.Text = data.total4p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock4p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 5:
                            data.AGPasteType5p2 = data.AGPasteTypep2;
                            lab_AGPasteType5p2.Text = data.AGPasteType5p2;
                            data.AGLotNo5p2 = data.AGLotNop2;
                            lab_AGLotNo5p2.Text = data.AGLotNo5p2;
                            data.date5p2 = data.datep2;
                            lab_Date5p2.Text = data.date5p2;
                            data.qrcode5p2 = data.qrcodep2;
                            lab_QRCode5p2.Text = data.qrcode5p2;
                            data.rpmMix5p2 = data.rpmMixp2;
                            lab_rpmMix5p2.Text = data.rpmMix5p2;
                            data.total5p2 = data.totalp2;
                            lab_totaltime5p2.Text = data.total5p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock5p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 6:
                            data.AGPasteType6p2 = data.AGPasteTypep2;
                            lab_AGPasteType6p2.Text = data.AGPasteType6p2;
                            data.AGLotNo6p2 = data.AGLotNop2;
                            lab_AGLotNo6p2.Text = data.AGLotNo6p2;
                            data.date6p2 = data.datep2;
                            lab_Date6p2.Text = data.date6p2;
                            data.qrcode6p2 = data.qrcodep2;
                            lab_QRCode6p2.Text = data.qrcode6p2;
                            data.rpmMix6p2 = data.rpmMixp2;
                            lab_rpmMix6p2.Text = data.rpmMix6p2;
                            data.total6p2 = data.totalp2;
                            lab_totaltime6p2.Text = data.total6p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock6p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 7:
                            data.AGPasteType7p2 = data.AGPasteTypep2;
                            lab_AGPasteType7p2.Text = data.AGPasteType7p2;
                            data.AGLotNo7p2 = data.AGLotNop2;
                            lab_AGLotNo7p2.Text = data.AGLotNo7p2;
                            data.date7p2 = data.datep2;
                            lab_Date7p2.Text = data.date7p2;
                            data.qrcode7p2 = data.qrcodep2;
                            lab_QRCode7p2.Text = data.qrcode7p2;
                            data.rpmMix7p2 = data.rpmMixp2;
                            lab_rpmMix7p2.Text = data.rpmMix7p2;
                            data.total7p2 = data.totalp2;
                            lab_totaltime7p2.Text = data.total7p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock7p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 8:
                            data.AGPasteType8p2 = data.AGPasteTypep2;
                            lab_AGPasteType8p2.Text = data.AGPasteType8p2;
                            data.AGLotNo8p2 = data.AGLotNop2;
                            lab_AGLotNo8p2.Text = data.AGLotNo8p2;
                            data.date8p2 = data.datep2;
                            lab_Date8p2.Text = data.date8p2;
                            data.qrcode8p2 = data.qrcodep2;
                            lab_QRCode8p2.Text = data.qrcode8p2;
                            data.rpmMix8p2 = data.rpmMixp2;
                            lab_rpmMix8p2.Text = data.rpmMix8p2;
                            data.total8p2 = data.totalp2;
                            lab_totaltime8p2.Text = data.total8p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock8p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 9:
                            data.AGPasteType9p2 = data.AGPasteTypep2;
                            lab_AGPasteType9p2.Text = data.AGPasteType9p2;
                            data.AGLotNo9p2 = data.AGLotNop2;
                            lab_AGLotNo9p2.Text = data.AGLotNo9p2;
                            data.date9p2 = data.datep2;
                            lab_Date9p2.Text = data.date9p2;
                            data.qrcode9p2 = data.qrcodep2;
                            lab_QRCode9p2.Text = data.qrcode9p2;
                            data.rpmMix9p2 = data.rpmMixp2;
                            lab_rpmMix9p2.Text = data.rpmMix9p2;
                            data.total9p2 = data.totalp2;
                            lab_totaltime9p2.Text = data.total9p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock9p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 10:
                            data.AGPasteType10p2 = data.AGPasteTypep2;
                            lab_AGPasteType10p2.Text = data.AGPasteType10p2;
                            data.AGLotNo10p2 = data.AGLotNop2;
                            lab_AGLotNo10p2.Text = data.AGLotNo10p2;
                            data.date10p2 = data.datep2;
                            lab_Date10p2.Text = data.date10p2;
                            data.qrcode10p2 = data.qrcodep2;
                            lab_QRCode10p2.Text = data.qrcode10p2;
                            data.rpmMix10p2 = data.rpmMixp2;
                            lab_rpmMix10p2.Text = data.rpmMix10p2;
                            data.total10p2 = data.totalp2;
                            lab_totaltime10p2.Text = data.total10p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock10p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 11:
                            data.AGPasteType11p2 = data.AGPasteTypep2;
                            lab_AGPasteType11p2.Text = data.AGPasteType11p2;
                            data.AGLotNo11p2 = data.AGLotNop2;
                            lab_AGLotNo11p2.Text = data.AGLotNo11p2;
                            data.date11p2 = data.datep2;
                            lab_Date11p2.Text = data.date11p2;
                            data.qrcode11p2 = data.qrcodep2;
                            lab_QRCode11p2.Text = data.qrcode11p2;
                            data.rpmMix11p2 = data.rpmMixp2;
                            lab_rpmMix11p2.Text = data.rpmMix11p2;
                            data.total11p2 = data.totalp2;
                            lab_totaltime11p2.Text = data.total11p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock11p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 12:
                            data.AGPasteType12p2 = data.AGPasteTypep2;
                            lab_AGPasteType12p2.Text = data.AGPasteType12p2;
                            data.AGLotNo12p2 = data.AGLotNop2;
                            lab_AGLotNo12p2.Text = data.AGLotNo12p2;
                            data.date12p2 = data.datep2;
                            lab_Date12p2.Text = data.date12p2;
                            data.qrcode12p2 = data.qrcodep2;
                            lab_QRCode12p2.Text = data.qrcode12p2;
                            data.rpmMix12p2 = data.rpmMixp2;
                            lab_rpmMix12p2.Text = data.rpmMix12p2;
                            data.total12p2 = data.totalp2;
                            lab_totaltime12p2.Text = data.total12p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock12p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 13:
                            data.AGPasteType13p2 = data.AGPasteTypep2;
                            lab_AGPasteType13p2.Text = data.AGPasteType13p2;
                            data.AGLotNo13p2 = data.AGLotNop2;
                            lab_AGLotNo13p2.Text = data.AGLotNo13p2;
                            data.date13p2 = data.datep2;
                            lab_Date13p2.Text = data.date13p2;
                            data.qrcode13p2 = data.qrcodep2;
                            lab_QRCode13p2.Text = data.qrcode13p2;
                            data.rpmMix13p2 = data.rpmMixp2;
                            lab_rpmMix13p2.Text = data.rpmMix13p2;
                            data.total13p2 = data.totalp2;
                            lab_totaltime13p2.Text = data.total13p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock13p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 14:
                            data.AGPasteType14p2 = data.AGPasteTypep2;
                            lab_AGPasteType14p2.Text = data.AGPasteType14p2;
                            data.AGLotNo14p2 = data.AGLotNop2;
                            lab_AGLotNo14p2.Text = data.AGLotNo14p2;
                            data.date14p2 = data.datep2;
                            lab_Date14p2.Text = data.date14p2;
                            data.qrcode14p2 = data.qrcodep2;
                            lab_QRCode14p2.Text = data.qrcode14p2;
                            data.rpmMix14p2 = data.rpmMixp2;
                            lab_rpmMix14p2.Text = data.rpmMix14p2;
                            data.total14p2 = data.totalp2;
                            lab_totaltime14p2.Text = data.total14p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock14p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 15:
                            data.AGPasteType15p2 = data.AGPasteTypep2;
                            lab_AGPasteType15p2.Text = data.AGPasteType15p2;
                            data.AGLotNo15p2 = data.AGLotNop2;
                            lab_AGLotNo15p2.Text = data.AGLotNo15p2;
                            data.date15p2 = data.datep2;
                            lab_Date15p2.Text = data.date15p2;
                            data.qrcode15p2 = data.qrcodep2;
                            lab_QRCode15p2.Text = data.qrcode15p2;
                            data.rpmMix15p2 = data.rpmMixp2;
                            lab_rpmMix15p2.Text = data.rpmMix15p2;
                            data.total15p2 = data.totalp2;
                            lab_totaltime15p2.Text = data.total15p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock15p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 16:
                            data.AGPasteType16p2 = data.AGPasteTypep2;
                            lab_AGPasteType16p2.Text = data.AGPasteType16p2;
                            data.AGLotNo16p2 = data.AGLotNop2;
                            lab_AGLotNo16p2.Text = data.AGLotNo16p2;
                            data.date16p2 = data.datep2;
                            lab_Date16p2.Text = data.date16p2;
                            data.qrcode16p2 = data.qrcodep2;
                            lab_QRCode16p2.Text = data.qrcode16p2;
                            data.rpmMix16p2 = data.rpmMixp2;
                            lab_rpmMix16p2.Text = data.rpmMix16p2;
                            data.total16p2 = data.totalp2;
                            lab_totaltime16p2.Text = data.total16p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock16p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 17:
                            data.AGPasteType17p2 = data.AGPasteTypep2;
                            lab_AGPasteType17p2.Text = data.AGPasteType17p2;
                            data.AGLotNo17p2 = data.AGLotNop2;
                            lab_AGLotNo17p2.Text = data.AGLotNo17p2;
                            data.date17p2 = data.datep2;
                            lab_Date17p2.Text = data.date17p2;
                            data.qrcode17p2 = data.qrcodep2;
                            lab_QRCode17p2.Text = data.qrcode17p2;
                            data.rpmMix17p2 = data.rpmMixp2;
                            lab_rpmMix17p2.Text = data.rpmMix17p2;
                            data.total17p2 = data.totalp2;
                            lab_totaltime17p2.Text = data.total17p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock17p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 18:
                            data.AGPasteType18p2 = data.AGPasteTypep2;
                            lab_AGPasteType18p2.Text = data.AGPasteType18p2;
                            data.AGLotNo18p2 = data.AGLotNop2;
                            lab_AGLotNo18p2.Text = data.AGLotNo18p2;
                            data.date18p2 = data.datep2;
                            lab_Date18p2.Text = data.date18p2;
                            data.qrcode18p2 = data.qrcodep2;
                            lab_QRCode18p2.Text = data.qrcode18p2;
                            data.rpmMix18p2 = data.rpmMixp2;
                            lab_rpmMix18p2.Text = data.rpmMix18p2;
                            data.total18p2 = data.totalp2;
                            lab_totaltime18p2.Text = data.total18p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock18p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 19:
                            data.AGPasteType19p2 = data.AGPasteTypep2;
                            lab_AGPasteType19p2.Text = data.AGPasteType19p2;
                            data.AGLotNo19p2 = data.AGLotNop2;
                            lab_AGLotNo19p2.Text = data.AGLotNo19p2;
                            data.date19p2 = data.datep2;
                            lab_Date19p2.Text = data.date19p2;
                            data.qrcode19p2 = data.qrcodep2;
                            lab_QRCode19p2.Text = data.qrcode19p2;
                            data.rpmMix19p2 = data.rpmMixp2;
                            lab_rpmMix19p2.Text = data.rpmMix19p2;
                            data.total19p2 = data.totalp2;
                            lab_totaltime19p2.Text = data.total19p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock19p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 20:
                            data.AGPasteType20p2 = data.AGPasteTypep2;
                            lab_AGPasteType20p2.Text = data.AGPasteType20p2;
                            data.AGLotNo20p2 = data.AGLotNop2;
                            lab_AGLotNo20p2.Text = data.AGLotNo20p2;
                            data.date20p2 = data.datep2;
                            lab_Date20p2.Text = data.date20p2;
                            data.qrcode20p2 = data.qrcodep2;
                            lab_QRCode20p2.Text = data.qrcode20p2;
                            data.rpmMix20p2 = data.rpmMixp2;
                            lab_rpmMix20p2.Text = data.rpmMix20p2;
                            data.total20p2 = data.totalp2;
                            lab_totaltime20p2.Text = data.total20p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock20p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 21:
                            data.AGPasteType21p2 = data.AGPasteTypep2;
                            lab_AGPasteType21p2.Text = data.AGPasteType21p2;
                            data.AGLotNo21p2 = data.AGLotNop2;
                            lab_AGLotNo21p2.Text = data.AGLotNo21p2;
                            data.date21p2 = data.datep2;
                            lab_Date21p2.Text = data.date21p2;
                            data.qrcode21p2 = data.qrcodep2;
                            lab_QRCode21p2.Text = data.qrcode21p2;
                            data.rpmMix21p2 = data.rpmMixp2;
                            lab_rpmMix21p2.Text = data.rpmMix21p2;
                            data.total21p2 = data.totalp2;
                            lab_totaltime21p2.Text = data.total21p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock21p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 22:
                            data.AGPasteType22p2 = data.AGPasteTypep2;
                            lab_AGPasteType22p2.Text = data.AGPasteType22p2;
                            data.AGLotNo22p2 = data.AGLotNop2;
                            lab_AGLotNo22p2.Text = data.AGLotNo22p2;
                            data.date22p2 = data.datep2;
                            lab_Date22p2.Text = data.date22p2;
                            data.qrcode22p2 = data.qrcodep2;
                            lab_QRCode22p2.Text = data.qrcode22p2;
                            data.rpmMix22p2 = data.rpmMixp2;
                            lab_rpmMix22p2.Text = data.rpmMix22p2;
                            data.total22p2 = data.totalp2;
                            lab_totaltime22p2.Text = data.total22p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock22p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 23:
                            data.AGPasteType23p2 = data.AGPasteTypep2;
                            lab_AGPasteType23p2.Text = data.AGPasteType23p2;
                            data.AGLotNo23p2 = data.AGLotNop2;
                            lab_AGLotNo23p2.Text = data.AGLotNo23p2;
                            data.date23p2 = data.datep2;
                            lab_Date23p2.Text = data.date23p2;
                            data.qrcode23p2 = data.qrcodep2;
                            lab_QRCode23p2.Text = data.qrcode23p2;
                            data.rpmMix23p2 = data.rpmMixp2;
                            lab_rpmMix23p2.Text = data.rpmMix23p2;
                            data.total23p2 = data.totalp2;
                            lab_totaltime23p2.Text = data.total23p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock23p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 24:
                            data.AGPasteType24p2 = data.AGPasteTypep2;
                            lab_AGPasteType24p2.Text = data.AGPasteType24p2;
                            data.AGLotNo24p2 = data.AGLotNop2;
                            lab_AGLotNo24p2.Text = data.AGLotNo24p2;
                            data.date24p2 = data.datep2;
                            lab_Date24p2.Text = data.date24p2;
                            data.qrcode24p2 = data.qrcodep2;
                            lab_QRCode24p2.Text = data.qrcode24p2;
                            data.rpmMix24p2 = data.rpmMixp2;
                            lab_rpmMix24p2.Text = data.rpmMix24p2;
                            data.total24p2 = data.totalp2;
                            lab_totaltime24p2.Text = data.total24p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock24p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 25:
                            data.AGPasteType25p2 = data.AGPasteTypep2;
                            lab_AGPasteType25p2.Text = data.AGPasteType25p2;
                            data.AGLotNo25p2 = data.AGLotNop2;
                            lab_AGLotNo25p2.Text = data.AGLotNo25p2;
                            data.date25p2 = data.datep2;
                            lab_Date25p2.Text = data.date25p2;
                            data.qrcode25p2 = data.qrcodep2;
                            lab_QRCode25p2.Text = data.qrcode25p2;
                            data.rpmMix25p2 = data.rpmMixp2;
                            lab_rpmMix25p2.Text = data.rpmMix25p2;
                            data.total25p2 = data.totalp2;
                            lab_totaltime25p2.Text = data.total25p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock25p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 26:
                            data.AGPasteType26p2 = data.AGPasteTypep2;
                            lab_AGPasteType26p2.Text = data.AGPasteType26p2;
                            data.AGLotNo26p2 = data.AGLotNop2;
                            lab_AGLotNo26p2.Text = data.AGLotNo26p2;
                            data.date26p2 = data.datep2;
                            lab_Date26p2.Text = data.date26p2;
                            data.qrcode26p2 = data.qrcodep2;
                            lab_QRCode26p2.Text = data.qrcode26p2;
                            data.rpmMix26p2 = data.rpmMixp2;
                            lab_rpmMix26p2.Text = data.rpmMix26p2;
                            data.total26p2 = data.totalp2;
                            lab_totaltime26p2.Text = data.total26p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock26p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 27:
                            data.AGPasteType27p2 = data.AGPasteTypep2;
                            lab_AGPasteType27p2.Text = data.AGPasteType27p2;
                            data.AGLotNo27p2 = data.AGLotNop2;
                            lab_AGLotNo27p2.Text = data.AGLotNo27p2;
                            data.date27p2 = data.datep2;
                            lab_Date27p2.Text = data.date27p2;
                            data.qrcode27p2 = data.qrcodep2;
                            lab_QRCode27p2.Text = data.qrcode27p2;
                            data.rpmMix27p2 = data.rpmMixp2;
                            lab_rpmMix27p2.Text = data.rpmMix27p2;
                            data.total27p2 = data.totalp2;
                            lab_totaltime27p2.Text = data.total27p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock27p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 28:
                            data.AGPasteType28p2 = data.AGPasteTypep2;
                            lab_AGPasteType28p2.Text = data.AGPasteType28p2;
                            data.AGLotNo28p2 = data.AGLotNop2;
                            lab_AGLotNo28p2.Text = data.AGLotNo28p2;
                            data.date28p2 = data.datep2;
                            lab_Date28p2.Text = data.date28p2;
                            data.qrcode28p2 = data.qrcodep2;
                            lab_QRCode28p2.Text = data.qrcode28p2;
                            data.rpmMix28p2 = data.rpmMixp2;
                            lab_rpmMix28p2.Text = data.rpmMix28p2;
                            data.total28p2 = data.totalp2;
                            lab_totaltime28p2.Text = data.total28p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock28p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 29:
                            data.AGPasteType29p2 = data.AGPasteTypep2;
                            lab_AGPasteType29p2.Text = data.AGPasteType29p2;
                            data.AGLotNo29p2 = data.AGLotNop2;
                            lab_AGLotNo29p2.Text = data.AGLotNo29p2;
                            data.date29p2 = data.datep2;
                            lab_Date29p2.Text = data.date29p2;
                            data.qrcode29p2 = data.qrcodep2;
                            lab_QRCode29p2.Text = data.qrcode29p2;
                            data.rpmMix29p2 = data.rpmMixp2;
                            lab_rpmMix29p2.Text = data.rpmMix29p2;
                            data.total29p2 = data.totalp2;
                            lab_totaltime29p2.Text = data.total29p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock29p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                        case 30:
                            data.AGPasteType30p2 = data.AGPasteTypep2;
                            lab_AGPasteType30p2.Text = data.AGPasteType30p2;
                            data.AGLotNo30p2 = data.AGLotNop2;
                            lab_AGLotNo30p2.Text = data.AGLotNo30p2;
                            data.date30p2 = data.datep2;
                            lab_Date30p2.Text = data.date30p2;
                            data.qrcode30p2 = data.qrcodep2;
                            lab_QRCode30p2.Text = data.qrcode30p2;
                            data.rpmMix30p2 = data.rpmMixp2;
                            lab_rpmMix30p2.Text = data.rpmMix30p2;
                            data.total30p2 = data.totalp2;
                            lab_totaltime30p2.Text = data.total30p2;
                            txt_TimeNewOutp2.Text = data.TransactionDatep2;
                            data.Stock30p2 = IDMATp2.Trim();
                            txt_QRinputp2.Clear();
                            break;
                    }
                }
                else
                {
                    g.SaveErrLog("SerialPort2 Connected Error [" + lbcomportChk2.Text + "]");
                    MessageBox.Show("การเชื่อมต่อมีปัญหา กรุณาตรวจสอบ COM Port (PC & Arduino) [" + lbcomportChk2.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                IDMATp2 = "";
            }
        }


        private void txt_OPinputp2_KeyPress(object sender, KeyPressEventArgs e)
        {
            TextBox tbx = (TextBox)sender;
            if (Convert.ToInt32(e.KeyChar) == 13)
            {
                if (!string.IsNullOrEmpty(ScanInput) && lab_QRCode1p2.Text != "")
                {
                    if (tbx.TextLength >= 4)
                    {
                        using (SqlConnection con = new SqlConnection(Properties.Settings.Default.APCSProDBConnectionString))
                        {
                            try
                            {
                                con.Open();
                            }
                            catch (Exception ex)
                            {
                                g.SaveErrLog2("[CONNECTION ERROR] " + ex.Message);
                                MessageBox.Show("[CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                return;
                            }
                            string str = "SELECT emp_num FROM [APCSProDB].[man].[users] WHERE emp_code1 = @OPNo";
                            using (SqlCommand cmd = new SqlCommand(str, con))
                            {
                                cmd.Parameters.Add("@OPNo", SqlDbType.VarChar).Value = txt_OPinputp2.Text;
                                SqlDataReader rd = cmd.ExecuteReader();

                                if (rd.Read())
                                {
                                    data.opidinputp2 = rd.GetValue(0).ToString();
                                    lab_OpNop2.Text = data.opidinputp2;
                                    g.SaveLog2(Properties.Settings.Default.MCNop2 + " INPUT OP NO [" + data.opidinputp2 + "]");
                                    // The Start handler selects manual tracking when USB is disabled.
                                    pic_StartMixp2.Enabled = true;
                                    //serialPort2.Write("9");
                                    //serialPort2.Write("1");
                                    //serialPort2.Write("4");
                                }
                                else
                                {
                                    g.SaveErrLog2("GET OPNO ERROR [" + tbx.Text + "]");
                                    MessageBox.Show("OPNo ไม่ถูกต้อง หรือไม่พบ OPNo นี้ในระบบ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                    tbx.Text = "";
                                    txt_OPinputp2.Text = "";
                                    lab_OpNop2.Text = "";
                                    txt_OPinputp2.Clear();
                                    txt_OPinputp2.Select();
                                    return;
                                }
                            }
                        }
                    }
                    else
                    {
                        g.SaveErrLog2("GET OPNO ERROR [" + tbx.Text + "]");
                        MessageBox.Show("OPNo ไม่ถูกต้อง หรือไม่พบ OPNo นี้ในระบบ [" + tbx.Text + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        tbx.Text = "";
                        txt_OPinputp2.Text = "";
                        lab_OpNop2.Text = "";
                        txt_OPinputp2.Select();
                        txt_OPinputp2.Clear();
                        return;
                    }
                }
                else
                {
                    g.SaveErrLog2("SCAN OPNO ERROR [" + tbx.TextLength.ToString() + "]");
                    MessageBox.Show("SCAN OPNO ERROR ยังไม่ได้ SCAN AG PASTE หรือ SCAN AG PASTE ไม่ถูกต้อง กรุณาตรวจสอบใหม่อีกครั้ง [" + tbx.TextLength.ToString() + "]", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    tbx.Text = "";
                    txt_OPinputp2.Text = "";
                    lab_OpNop2.Text = "";
                    txt_OPinputp2.Select();
                    txt_OPinputp2.Clear();
                    return;
                }
            }
        }

        private void txt_OPinputp2_Click(object sender, EventArgs e)
        {
            txt_OPinputp2.Text = "";
        }



        private void timer1_Tick(object sender, EventArgs e)
        {
            if (manualFinish1.HasValue)
            {
                UpdateManualMixTimer(false);
                return;
            }

            counter--;
            this.ProgressBar1.Increment(1);
            ProgressBar1.Maximum = 900;
            lab_coutdown.Text = (data.FinishTime - DateTime.Now).ToString("mm\\:ss");
            pic_StartMix.Image = Properties.Resources.Start;
            if (lab_coutdown.Text == "00:00") { ProgressBar1.Value = 900; }
            if (ProgressBar1.Value >= 900)
            {
                timer1.Stop();
                pic_EndMix.Enabled = true;
                pic_EndMix.Image = Properties.Resources.EndRed;
                pic_StartMix.Image = Properties.Resources.StartGray;
                lab_coutdown.Text = "00:00";
                WriteSerialPort(serialPort1, Properties.Settings.Default.USBPort1, "6", "1", "2");
            }
            //if (data.total == data.totalmin15)
            //{
            //    counter--;
            //    this.ProgressBar1.Increment(1);
            //    ProgressBar1.Maximum = 900;
            //    lab_coutdown.Text = (data.FinishTime - DateTime.Now).ToString("mm\\:ss");
            //    pic_StartMix.Image = Properties.Resources.Start;
            //    if (ProgressBar1.Value >= 900 )
            //    {
            //        timer1.Stop();
            //        pic_EndMix.Enabled = true;
            //        pic_EndMix.Image = Properties.Resources.EndRed;
            //        pic_StartMix.Image = Properties.Resources.StartGray;
            //        lab_coutdown.Text = "00:00";
            //        serialPort1.Write("6");
            //        serialPort1.Write("1");
            //        serialPort1.Write("2");
            //    }
            //}
            //else
            //{
            //    counter--;
            //    this.ProgressBar1.Increment(1);
            //    ProgressBar1.Maximum = 3600;
            //    lab_coutdown.Text = (data.FinishTime - DateTime.Now).ToString("mm\\:ss");
            //    pic_StartMix.Image = Properties.Resources.Start;
            //    if (ProgressBar1.Value == 3600)
            //    {
            //        timer1.Stop();
            //        pic_EndMix.Enabled = true;
            //        pic_EndMix.Image = Properties.Resources.EndRed;
            //        pic_StartMix.Image = Properties.Resources.StartGray;
            //        lab_coutdown.Text = "00:00";
            //        serialPort1.Write("6");
            //        serialPort1.Write("1");
            //        serialPort1.Write("2");
            //    }
            //}

        }

        private void timer2_Tick(object sender, EventArgs e)
        {
            if (manualFinish2.HasValue)
            {
                UpdateManualMixTimer(true);
                return;
            }

            if (data.totalp2 == data.totalmin15)
            {
                counterp2--;
                this.progressBar2.Increment(1);
                progressBar2.Maximum = 900;
                lab_coutdownp2.Text = (data.FinishTimep2 - DateTime.Now).ToString("mm\\:ss");
                pic_StartMixp2.Image = Properties.Resources.Start;
                if (progressBar2.Value >= 900)
                {
                    pic_EndMixp2.Enabled = true;
                    pic_EndMixp2.Image = Properties.Resources.EndRed;
                    pic_StartMixp2.Image = Properties.Resources.StartGray;
                    timer2.Stop();
                    lab_coutdownp2.Text = "00:00";
                    WriteSerialPort(serialPort2, Properties.Settings.Default.USBPort2, "6", "1", "2");
                }
            }
            else
            {
                counterp2--;
                this.progressBar2.Increment(1);
                progressBar2.Maximum = 3600;
                lab_coutdownp2.Text = (data.FinishTimep2 - DateTime.Now).ToString("mm\\:ss");
                pic_StartMixp2.Image = Properties.Resources.Start;
                if (progressBar2.Value == 3600)
                {
                    pic_EndMixp2.Enabled = true;
                    pic_EndMixp2.Image = Properties.Resources.EndRed;
                    pic_StartMixp2.Image = Properties.Resources.StartGray;
                    timer2.Stop();
                    lab_coutdownp2.Text = "00:00";
                    WriteSerialPort(serialPort2, Properties.Settings.Default.USBPort2, "6", "1", "2");
                }
            }
        }


        private void timer3_Tick(object sender, EventArgs e)
        {
            if (--countdown <= 0)
            {
                WriteSerialPort(serialPort1, Properties.Settings.Default.USBPort1, "8");
                timer3.Stop();
                timer3.Tick -= timer3_Tick;
            }
        }

        private void timer4_Tick(object sender, EventArgs e)
        {
            if (--countdownp2 <= 0)
            {
                WriteSerialPort(serialPort2, Properties.Settings.Default.USBPort2, "8");
                timer4.Stop();
                timer4.Tick -= timer4_Tick;
            }
        }

        private void MixProcess_Resize(object sender, EventArgs e)
        {
            //this.Size = new Size(1600,900);
        }

        public void CheckNetworkStatus()
        {
            using (SqlConnection con = new SqlConnection(Properties.Settings.Default.APCSProDBConnectionString))
            {
                try
                {
                    con.Open();
                    lblNetworkStatus.Text = "Network Status :";
                    lblNetworkChk.Text = "ONLINE";
                    lblNetworkChk.ForeColor = Color.Green;
                    lblNetworkStatus.ForeColor = Color.Green;
                }
                catch (Exception ex)
                {
                    g.SaveErrLog2("[CONNECTION ERROR] " + ex.Message);
                    MessageBox.Show("[CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    lblNetworkStatus.Text = "Network Status :";
                    lblNetworkChk.Text = "OFFLINE";
                    lblNetworkChk.ForeColor = Color.Red;
                    lblNetworkStatus.ForeColor = Color.Red;
                    g.SaveErrLog2("Network Lan problem.");
                    return;
                }
            }
        }

        private void pic_StartMixp2_Click(object sender, EventArgs e)
        {
            // Manual tracking never enters the production database path.
            if (IsPortDisabled(Properties.Settings.Default.USBPort2))
            {
                StartManualMix(true);
                return;
            }

            pic_StartMixp2.Enabled = false;
            pic_StartMixp2.Image = Properties.Resources.StartGray;
            pic_StartMixp2.Image = Properties.Resources.StartGreen;
            txt_starttimemixp2.BackColor = Color.PaleGreen;
            txt_OPinputp2.Enabled = false;
            txt_QRinputp2.Enabled = false;
            btn_clearallp2.Enabled = false;
            txt_QRinputp2.Text = "";
            txt_QRinputp2.Text = "";
            progressBar2.Value = 0;

            data.StartTimep2 = DateTime.Now;
            txt_starttimemixp2.Text = data.StartTimep2.ToString();
            if (data.totalp2 == "15")
            {
                DateTime x15min = data.StartTimep2.AddMinutes(15);
                data.FinishTimep2 = x15min;
                counterp2 = 900;
                txt_finishtimemixp2.Text = data.FinishTimep2.ToString();
                timer2.Start();
                g.SaveLog2(Properties.Settings.Default.MCNop2 + " START MIX [" + data.StartTimep2 + "]");
                WriteSerialPort(serialPort2, Properties.Settings.Default.USBPort2, "8", "3", "7", "5", "0");
            }
            else
            {
                DateTime x60min = data.StartTimep2.AddHours(1);
                data.FinishTimep2 = x60min;
                counterp2 = 3600;
                txt_finishtimemixp2.Text = x60min.ToString();
                timer2.Start();
                g.SaveLog2(Properties.Settings.Default.MCNop2 + " START MIX [" + data.StartTimep2 + "]");
                WriteSerialPort(serialPort2, Properties.Settings.Default.USBPort2, "8", "3", "7", "5", "0");
            }
            using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
            {

                con.Open();
                try
                {
                    for (int i = 0; i < qrLoopCountp2; i++)
                    {
                        string str = "INSERT INTO [DBx].[MAT].[MixAGPaste] ([MixMCNo],[Date],[AGPasteType],[AGPasteLotNo],[QRCode],[RPMMixing],[OPNoStart],[StartTimeMix],[FinishTimeMix],[TotalTime]) VALUES" +
                        "(@MixMCNo, @Date, @AGPasteType, @AGPasteLotNo, @QRCode, @RPMMixing, @OPNoStart, @StartTimeMix, @FinishTimeMix, @TotalTime)";

                        string str1 = "INSERT INTO [DBx].[MAT].[__Transaction] ([StockItemID],[UserID],[TransactionType],[Quantity],[TransactionDate],[Comments],[Location]) VALUES " +
                        "(@StockItemID,@UserID,@TransactionType,@Quantity,@TransactionDate,@Comments,@Location)";

                        string str2 = "INSERT INTO [DBx].[MAT].[__Transaction] ([StockItemID],[UserID],[TransactionType],[Quantity],[TransactionDate],[Comments],[Location]) VALUES " +
                        "(@StockItemID,@UserID,@TransactionType,@Quantity,@TransactionDate,@Comments,@Location)";

                        using (SqlCommand cmd = new SqlCommand(str, con))
                        {
                            using (SqlCommand cmd1 = new SqlCommand(str1, con))
                            {
                                using (SqlCommand cmd2 = new SqlCommand(str2, con))
                                {
                                    switch (i + 1)
                                    {
                                        case 1:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date1p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType1p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo1p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode1p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock1p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock1p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 2:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date2p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType2p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo2p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode2p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock2p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock2p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 3:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date3p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType3p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo3p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode3p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock3p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock3p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 4:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date4p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType4p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo4p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode4p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock4p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock4p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 5:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date5p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType5p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo5p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode5p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock5p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock5p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 6:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date6p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType6p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo6p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode6p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock6p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock6p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 7:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date7p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType7p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo7p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode7p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock7p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock7p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 8:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date8p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType8p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo8p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode8p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock8p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock8p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 9:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date9p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType9p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo9p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode9p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock9p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock9p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 10:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date10p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType10p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo10p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode10p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock10p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock10p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 11:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date11p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType11p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo11p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode11p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock11p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock11p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 12:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date12p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType12p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo12p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode12p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock12p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock12p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 13:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date13p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType13p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo13p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode13p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock13p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock13p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 14:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date14p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType14p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo14p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode14p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock14p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock14p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 15:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date15p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType15p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo15p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode15p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock15p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock15p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 16:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date16p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType16p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo16p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode16p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock16p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock16p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 17:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date17p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType17p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo17p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode17p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock17p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock17p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 18:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date18p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType18p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo18p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode18p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock18p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock18p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 19:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date19p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType19p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo19p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode19p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock19p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock19p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 20:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date20p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType20p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo20p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode20p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock20p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock20p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 21:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date21p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType21p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo21p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode21p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock21p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock21p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 22:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date22p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType22p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo22p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode22p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock22p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock22p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 23:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date23p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType23p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo23p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode23p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock23p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock23p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 24:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date24p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType24p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo24p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode24p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock24p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock24p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 25:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date25p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType25p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo25p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode25p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock25p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock25p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 26:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date26p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType26p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo26p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode26p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock26p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock26p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 27:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date27p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType27p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo27p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode27p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock27p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock27p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 28:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date28p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType28p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo28p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode28p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock28p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock28p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 29:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date29p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType29p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo29p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode29p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock29p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock29p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                        case 30:
                                            cmd.Parameters.Clear();
                                            cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                                            cmd.Parameters.Add("@Date", SqlDbType.VarChar).Value = lab_Date30p2.Text;
                                            cmd.Parameters.Add("@AGPasteType", SqlDbType.VarChar).Value = lab_AGPasteType30p2.Text;
                                            cmd.Parameters.Add("@AGPasteLotNo", SqlDbType.VarChar).Value = lab_AGLotNo30p2.Text;
                                            cmd.Parameters.Add("@QRCode", SqlDbType.VarChar).Value = lab_QRCode30p2.Text;
                                            cmd.Parameters.Add("@RPMMixing", SqlDbType.VarChar).Value = data.rpmMixp2;
                                            cmd.Parameters.Add("@OPNoStart", SqlDbType.VarChar).Value = lab_OpNop2.Text;
                                            cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                                            cmd.Parameters.Add("@FinishTimeMix", SqlDbType.DateTime).Value = data.FinishTimep2;
                                            cmd.Parameters.Add("@TotalTime", SqlDbType.VarChar).Value = data.totalp2;
                                            cmd1.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock30p2;
                                            cmd1.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd1.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingIn;
                                            cmd1.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd1.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.StartTimep2;
                                            cmd1.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd1.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            cmd2.Parameters.Add("@StockItemID", SqlDbType.VarChar).Value = data.Stock30p2;
                                            cmd2.Parameters.Add("@UserID", SqlDbType.VarChar).Value = data.opidinputp2;
                                            cmd2.Parameters.Add("@TransactionType", SqlDbType.VarChar).Value = MixingOut;
                                            cmd2.Parameters.Add("@Quantity", SqlDbType.VarChar).Value = Quantity;
                                            cmd2.Parameters.Add("@TransactionDate", SqlDbType.VarChar).Value = data.FinishTimep2;
                                            cmd2.Parameters.Add("@Comments", SqlDbType.VarChar).Value = DBNull.Value;
                                            cmd2.Parameters.Add("@Location", SqlDbType.VarChar).Value = Location;
                                            break;
                                    }
                                    cmd.ExecuteNonQuery();
                                    cmd1.ExecuteNonQuery();
                                    cmd2.ExecuteNonQuery();
                                }
                            }
                        }

                    }
                    timer2.Start();
                    data.progressbar2 = progressBar2.Value;
                    g.SaveLog2(Properties.Settings.Default.MCNop2 + " START LOT");
                    g.WriteXML2(Properties.Settings.Default.MCNop2, data);
                }
                catch (Exception ex)
                {
                    g.SaveErrLog2("[INSERT DATA CONNECTION ERROR] " + ex.Message);
                    MessageBox.Show("[INSERT DATA CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
        }

        private void pic_EndMixp2_Click(object sender, EventArgs e)
        {
            // Manual tracking never enters the production database path.
            if (manualFinish2.HasValue || IsPortDisabled(Properties.Settings.Default.USBPort2))
            {
                EndManualMix(true);
                return;
            }

            using (SqlConnection con = new SqlConnection(Properties.Settings.Default.DBxDBConnectionString))
            {
                try
                {
                    con.Open();
                }
                catch (Exception ex)
                {
                    g.SaveErrLog2("[UPDATE DATA CONNECTION ERROR] " + ex.Message);
                    MessageBox.Show("[UPDATE DATA CONNECTION ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                data.EndTimep2 = DateTime.Now;
                txt_EnxLotMixTimep2.Text = data.EndTimep2.ToString();
                string str = "UPDATE [DBx].[MAT].[MixAGPaste] SET [OPNoEnd] = @OPNoEnd,[EndLot] = @EndLot,[InputMc] = @InputMc,[Remark] =@Remark WHERE MixMCNo = @MixMCNo and StartTimeMix = @StartTimeMix";
                using (SqlCommand cmd = new SqlCommand(str, con))
                {
                    cmd.Parameters.Clear();
                    cmd.Parameters.Add("@OPNoEnd", SqlDbType.VarChar).Value = data.opidinputp2;
                    cmd.Parameters.Add("@EndLot", SqlDbType.DateTime).Value = data.EndTimep2;
                    cmd.Parameters.Add("@InputMc", SqlDbType.VarChar).Value = DBNull.Value;
                    cmd.Parameters.Add("@Remark", SqlDbType.VarChar).Value = DBNull.Value;
                    cmd.Parameters.Add("@MixMCNo", SqlDbType.VarChar).Value = Properties.Settings.Default.MCNop2;
                    cmd.Parameters.Add("@StartTimeMix", SqlDbType.DateTime).Value = data.StartTimep2;
                    try
                    {
                        cmd.ExecuteNonQuery();
                        countdownp2 = 30;
                        timer4.Interval = 1000;
                        timer4.Tick += timer4_Tick;
                        timer4.Start();
                        g.SaveLog2(Properties.Settings.Default.MCNop2 + " END LOT");
                        txt_QRinputp2.Enabled = true;
                        txt_OPinputp2.Enabled = true;
                        txt_QRinputp2.Focus();
                        txt_QRinputp2.Select();
                        MessageBox.Show(" END MIX AG PASTE กรุณากด OK เพื่อทำการ MIX AG PASTE ใหม่ ", "COMPLETE", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        qrLoopCount = 0;
                        lab_Totallotinputp2.Text = "0";
                        pic_EndMixp2.Enabled = false;
                        clearAllp2();

                        WriteSerialPort(serialPort2, Properties.Settings.Default.USBPort2, "7", "9", "1", "3", "4");

                        string fdel = g.PathState + Properties.Settings.Default.MCNop2 + ".xml";
                        if (File.Exists(fdel)) File.Delete(fdel);
                        return;
                    }
                    catch (Exception ex)
                    {
                        g.SaveErrLog2("[UPDATE DATA ERROR] " + ex.Message);
                        MessageBox.Show("[UPDATE DATA ERROR] " + ex.Message, "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
            }
        }
        public void ConPortChk()
        {
            //////////////////////////////////////////////////////////////////// เปิดด้วย
            String portName = Properties.Settings.Default.USBPort1;
            try
            {
                if (portName == "DISABLE")
                {
                    serialPort1.PortName = "COM1";
                    lbcomportChk.Text = "Port1 Disabled";
                    lbcomportChk.ForeColor = Color.Gray;
                }
                else if (portName == "COM1")
                {
                    serialPort1.PortName = portName;
                    serialPort1.BaudRate = 9600;
                    serialPort1.Open();
                    lbcomportChk.Text = "Connected Port1";
                    lbcomportChk.ForeColor = Color.Green;
                    //serialPort1.Write("4");
                    //serialPort1.Write("1");
                    //serialPort1.Write("3");
                    //serialPort1.Write("7");
                    //serialPort1.Write("8");
                }
                else
                {
                    lbcomportChk.Text = "Connected Error";
                    lbcomportChk.ForeColor = Color.Red;
                    MessageBox.Show("โปรดตรวจสอบ port 1 number or check your connection Arduino Nano");
                }
            }
            catch
            {
                lbcomportChk.Text = "Connected Error";
                lbcomportChk.ForeColor = Color.Red;
                MessageBox.Show("โปรดตรวจสอบ connection Arduino Nano");
            }
        }
        public void ConPortChk2()
        {
            //////////////////////////////////////////////////////////////////// เปิดด้วย
            String portName = Properties.Settings.Default.USBPort2;
            try
            {
                if (portName == "DISABLE")
                {
                    serialPort2.PortName = "COM2";
                    lbcomportChk2.Text = "Port2 Disabled";
                    lbcomportChk2.ForeColor = Color.Gray;
                }
                else if (portName != "")
                {
                    serialPort2.PortName = portName;
                    serialPort2.BaudRate = 9600;
                    serialPort2.Open();
                    lbcomportChk2.Text = "Connected Port2";
                    lbcomportChk2.ForeColor = Color.Green;
                    //serialPort2.Write("4");
                    //serialPort2.Write("1");
                    //serialPort2.Write("3");
                    //serialPort2.Write("7");
                    //serialPort2.Write("8");
                }
                else
                {
                    lbcomportChk2.Text = "Connected Error";
                    lbcomportChk2.ForeColor = Color.Red;
                    MessageBox.Show("โปรดตรวจสอบ port 2 number or check your connection Arduino Nano");
                }
            }
            catch
            {
                lbcomportChk2.Text = "Connected Error";
                lbcomportChk2.ForeColor = Color.Red;
                MessageBox.Show("โปรดตรวจสอบ connection Arduino Nano");
            }
        }

        private void serialPort1_DataReceived(object sender, SerialDataReceivedEventArgs e)
        {
            lb_log1.Invoke((MethodInvoker)(() => txt_Mixlog01.AppendText(serialPort1.ReadExisting())));
            string logarduino = txt_Mixlog01.Text.Trim();
            txt_Mixlog01.Text += serialPort1.ReadExisting().ToString();
            SetText(txt_Mixlog01.Text.ToString());

            //g.SaveLog("State DB-MIX-01 :  [" + logarduino + "]");
        }
        private void serialPort2_DataReceived(object sender, SerialDataReceivedEventArgs e)
        {
            lb_log2.Invoke((MethodInvoker)(() => txt_Mixlog02.AppendText(serialPort2.ReadExisting())));
            string logarduino2 = txt_Mixlog02.Text.Trim();
            txt_Mixlog02.Text += serialPort2.ReadExisting().ToString();
            SetText(txt_Mixlog02.Text.ToString());

            //g.SaveLog2("State DB-MIX-02 :  [" + logarduino2 + "]");
        }


        delegate void SetTextCallback(string text);
        delegate void SetTextCallback2(string text2);
        private void SetText(string text)
        {
            try
            {

                if (this.lb_log1.InvokeRequired)
                {
                    SetTextCallback d = new SetTextCallback(SetText);
                    this.Invoke(d, new object[] { text });
                }
                else
                {
                    this.lb_Mixlog01.Text = text.Trim().Substring(text.Length - 5);
                }
            }
            catch (Exception ex) { }
        }
        private void SetText2(string text2)
        {
            if (this.lb_log2.InvokeRequired)
            {
                SetTextCallback2 d = new SetTextCallback2(SetText2);
                this.Invoke(d, new object[] { text2 });
            }
            else
            {
                this.lb_Mixlog02.Text = text2.Trim().Substring(text2.Length - 5);
            }
        }
    }


    public class data
    {
        public int qrLoopCount { get; set; }
        public int qrLoopCountp2 { get; set; }
        public string totalmin15 { get; set; }
        public string totalmin60 { get; set; }
        public string totalmin15p2 { get; set; }
        public string totalmin60p2 { get; set; }
        public string mcno { get; set; }
        public string mcnop2 { get; set; }
        public string opidinput { get; set; }
        public string opidinputp2 { get; set; }
        public string opno { get; set; }
        public string opnop2 { get; set; }
        public DateTime StartTime { get; set; }
        public DateTime StartTimep2 { get; set; }
        public DateTime FinishTime { get; set; }
        public DateTime FinishTimep2 { get; set; }
        public DateTime EndTime { get; set; }
        public DateTime EndTimep2 { get; set; }
        public DateTime timenow { get; set; }

        public DateTime timenowp2 { get; set; }
        public string TransactionDate { get; set; }
        public string TransactionDatep2 { get; set; }
        public string dirPath { get; set; }
        public int progressbar { get; set; }
        public int progressbar2 { get; set; }


        public string date { get; set; }
        public string date1 { get; set; }
        public string date2 { get; set; }
        public string date3 { get; set; }
        public string date4 { get; set; }
        public string date5 { get; set; }
        public string date6 { get; set; }
        public string date7 { get; set; }
        public string date8 { get; set; }
        public string date9 { get; set; }
        public string date10 { get; set; }
        public string date11 { get; set; }
        public string date12 { get; set; }
        public string date13 { get; set; }
        public string date14 { get; set; }
        public string date15 { get; set; }
        public string date16 { get; set; }
        public string date17 { get; set; }
        public string date18 { get; set; }
        public string date19 { get; set; }
        public string date20 { get; set; }
        public string date21 { get; set; }
        public string date22 { get; set; }
        public string date23 { get; set; }
        public string date24 { get; set; }
        public string date25 { get; set; }
        public string date26 { get; set; }
        public string date27 { get; set; }
        public string date28 { get; set; }
        public string date29 { get; set; }
        public string date30 { get; set; }

        public string AGPasteType { get; set; }
        public string AGPasteType1 { get; set; }
        public string AGPasteType2 { get; set; }
        public string AGPasteType3 { get; set; }
        public string AGPasteType4 { get; set; }
        public string AGPasteType5 { get; set; }
        public string AGPasteType6 { get; set; }
        public string AGPasteType7 { get; set; }
        public string AGPasteType8 { get; set; }
        public string AGPasteType9 { get; set; }
        public string AGPasteType10 { get; set; }
        public string AGPasteType11 { get; set; }
        public string AGPasteType12 { get; set; }
        public string AGPasteType13 { get; set; }
        public string AGPasteType14 { get; set; }
        public string AGPasteType15 { get; set; }
        public string AGPasteType16 { get; set; }
        public string AGPasteType17 { get; set; }
        public string AGPasteType18 { get; set; }
        public string AGPasteType19 { get; set; }
        public string AGPasteType20 { get; set; }
        public string AGPasteType21 { get; set; }
        public string AGPasteType22 { get; set; }
        public string AGPasteType23 { get; set; }
        public string AGPasteType24 { get; set; }
        public string AGPasteType25 { get; set; }
        public string AGPasteType26 { get; set; }
        public string AGPasteType27 { get; set; }
        public string AGPasteType28 { get; set; }
        public string AGPasteType29 { get; set; }
        public string AGPasteType30 { get; set; }



        public string AGLotNo { get; set; }
        public string AGLotNo1 { get; set; }
        public string AGLotNo2 { get; set; }
        public string AGLotNo3 { get; set; }
        public string AGLotNo4 { get; set; }
        public string AGLotNo5 { get; set; }
        public string AGLotNo6 { get; set; }
        public string AGLotNo7 { get; set; }
        public string AGLotNo8 { get; set; }
        public string AGLotNo9 { get; set; }
        public string AGLotNo10 { get; set; }
        public string AGLotNo11 { get; set; }
        public string AGLotNo12 { get; set; }
        public string AGLotNo13 { get; set; }
        public string AGLotNo14 { get; set; }
        public string AGLotNo15 { get; set; }
        public string AGLotNo16 { get; set; }
        public string AGLotNo17 { get; set; }
        public string AGLotNo18 { get; set; }
        public string AGLotNo19 { get; set; }
        public string AGLotNo20 { get; set; }
        public string AGLotNo21 { get; set; }
        public string AGLotNo22 { get; set; }
        public string AGLotNo23 { get; set; }
        public string AGLotNo24 { get; set; }
        public string AGLotNo25 { get; set; }
        public string AGLotNo26 { get; set; }
        public string AGLotNo27 { get; set; }
        public string AGLotNo28 { get; set; }
        public string AGLotNo29 { get; set; }
        public string AGLotNo30 { get; set; }


        public string qrcode { get; set; }
        public string qrcode1 { get; set; }
        public string qrcode2 { get; set; }
        public string qrcode3 { get; set; }
        public string qrcode4 { get; set; }
        public string qrcode5 { get; set; }
        public string qrcode6 { get; set; }
        public string qrcode7 { get; set; }
        public string qrcode8 { get; set; }
        public string qrcode9 { get; set; }
        public string qrcode10 { get; set; }
        public string qrcode11 { get; set; }
        public string qrcode12 { get; set; }
        public string qrcode13 { get; set; }
        public string qrcode14 { get; set; }
        public string qrcode15 { get; set; }
        public string qrcode16 { get; set; }
        public string qrcode17 { get; set; }
        public string qrcode18 { get; set; }
        public string qrcode19 { get; set; }
        public string qrcode20 { get; set; }
        public string qrcode21 { get; set; }
        public string qrcode22 { get; set; }
        public string qrcode23 { get; set; }
        public string qrcode24 { get; set; }
        public string qrcode25 { get; set; }
        public string qrcode26 { get; set; }
        public string qrcode27 { get; set; }
        public string qrcode28 { get; set; }
        public string qrcode29 { get; set; }
        public string qrcode30 { get; set; }

        public string rpmMix { get; set; }
        public string rpmMix1 { get; set; }
        public string rpmMix2 { get; set; }
        public string rpmMix3 { get; set; }
        public string rpmMix4 { get; set; }
        public string rpmMix5 { get; set; }
        public string rpmMix6 { get; set; }
        public string rpmMix7 { get; set; }
        public string rpmMix8 { get; set; }
        public string rpmMix9 { get; set; }
        public string rpmMix10 { get; set; }
        public string rpmMix11 { get; set; }
        public string rpmMix12 { get; set; }
        public string rpmMix13 { get; set; }
        public string rpmMix14 { get; set; }
        public string rpmMix15 { get; set; }
        public string rpmMix16 { get; set; }
        public string rpmMix17 { get; set; }
        public string rpmMix18 { get; set; }
        public string rpmMix19 { get; set; }
        public string rpmMix20 { get; set; }
        public string rpmMix21 { get; set; }
        public string rpmMix22 { get; set; }
        public string rpmMix23 { get; set; }
        public string rpmMix24 { get; set; }
        public string rpmMix25 { get; set; }
        public string rpmMix26 { get; set; }
        public string rpmMix27 { get; set; }
        public string rpmMix28 { get; set; }
        public string rpmMix29 { get; set; }
        public string rpmMix30 { get; set; }

        public string total { get; set; }
        public string total1 { get; set; }
        public string total2 { get; set; }
        public string total3 { get; set; }
        public string total4 { get; set; }
        public string total5 { get; set; }
        public string total6 { get; set; }
        public string total7 { get; set; }
        public string total8 { get; set; }
        public string total9 { get; set; }
        public string total10 { get; set; }
        public string total11 { get; set; }
        public string total12 { get; set; }
        public string total13 { get; set; }
        public string total14 { get; set; }
        public string total15 { get; set; }
        public string total16 { get; set; }
        public string total17 { get; set; }
        public string total18 { get; set; }
        public string total19 { get; set; }
        public string total20 { get; set; }
        public string total21 { get; set; }
        public string total22 { get; set; }
        public string total23 { get; set; }
        public string total24 { get; set; }
        public string total25 { get; set; }
        public string total26 { get; set; }
        public string total27 { get; set; }
        public string total28 { get; set; }
        public string total29 { get; set; }
        public string total30 { get; set; }

        public string Stock1 { get; set; }
        public string Stock2 { get; set; }
        public string Stock3 { get; set; }
        public string Stock4 { get; set; }
        public string Stock5 { get; set; }
        public string Stock6 { get; set; }
        public string Stock7 { get; set; }
        public string Stock8 { get; set; }
        public string Stock9 { get; set; }
        public string Stock10 { get; set; }
        public string Stock11 { get; set; }
        public string Stock12 { get; set; }
        public string Stock13 { get; set; }
        public string Stock14 { get; set; }
        public string Stock15 { get; set; }
        public string Stock16 { get; set; }
        public string Stock17 { get; set; }
        public string Stock18 { get; set; }
        public string Stock19 { get; set; }
        public string Stock20 { get; set; }
        public string Stock21 { get; set; }
        public string Stock22 { get; set; }
        public string Stock23 { get; set; }
        public string Stock24 { get; set; }
        public string Stock25 { get; set; }
        public string Stock26 { get; set; }
        public string Stock27 { get; set; }
        public string Stock28 { get; set; }
        public string Stock29 { get; set; }
        public string Stock30 { get; set; }


        public string datep2 { get; set; }
        public string date1p2 { get; set; }
        public string date2p2 { get; set; }
        public string date3p2 { get; set; }
        public string date4p2 { get; set; }
        public string date5p2 { get; set; }
        public string date6p2 { get; set; }
        public string date7p2 { get; set; }
        public string date8p2 { get; set; }
        public string date9p2 { get; set; }
        public string date10p2 { get; set; }
        public string date11p2 { get; set; }
        public string date12p2 { get; set; }
        public string date13p2 { get; set; }
        public string date14p2 { get; set; }
        public string date15p2 { get; set; }
        public string date16p2 { get; set; }
        public string date17p2 { get; set; }
        public string date18p2 { get; set; }
        public string date19p2 { get; set; }
        public string date20p2 { get; set; }
        public string date21p2 { get; set; }
        public string date22p2 { get; set; }
        public string date23p2 { get; set; }
        public string date24p2 { get; set; }
        public string date25p2 { get; set; }
        public string date26p2 { get; set; }
        public string date27p2 { get; set; }
        public string date28p2 { get; set; }
        public string date29p2 { get; set; }
        public string date30p2 { get; set; }

        public string AGPasteTypep2 { get; set; }
        public string AGPasteType1p2 { get; set; }
        public string AGPasteType2p2 { get; set; }
        public string AGPasteType3p2 { get; set; }
        public string AGPasteType4p2 { get; set; }
        public string AGPasteType5p2 { get; set; }
        public string AGPasteType6p2 { get; set; }
        public string AGPasteType7p2 { get; set; }
        public string AGPasteType8p2 { get; set; }
        public string AGPasteType9p2 { get; set; }
        public string AGPasteType10p2 { get; set; }
        public string AGPasteType11p2 { get; set; }
        public string AGPasteType12p2 { get; set; }
        public string AGPasteType13p2 { get; set; }
        public string AGPasteType14p2 { get; set; }
        public string AGPasteType15p2 { get; set; }
        public string AGPasteType16p2 { get; set; }
        public string AGPasteType17p2 { get; set; }
        public string AGPasteType18p2 { get; set; }
        public string AGPasteType19p2 { get; set; }
        public string AGPasteType20p2 { get; set; }
        public string AGPasteType21p2 { get; set; }
        public string AGPasteType22p2 { get; set; }
        public string AGPasteType23p2 { get; set; }
        public string AGPasteType24p2 { get; set; }
        public string AGPasteType25p2 { get; set; }
        public string AGPasteType26p2 { get; set; }
        public string AGPasteType27p2 { get; set; }
        public string AGPasteType28p2 { get; set; }
        public string AGPasteType29p2 { get; set; }
        public string AGPasteType30p2 { get; set; }



        public string AGLotNop2 { get; set; }
        public string AGLotNo1p2 { get; set; }
        public string AGLotNo2p2 { get; set; }
        public string AGLotNo3p2 { get; set; }
        public string AGLotNo4p2 { get; set; }
        public string AGLotNo5p2 { get; set; }
        public string AGLotNo6p2 { get; set; }
        public string AGLotNo7p2 { get; set; }
        public string AGLotNo8p2 { get; set; }
        public string AGLotNo9p2 { get; set; }
        public string AGLotNo10p2 { get; set; }
        public string AGLotNo11p2 { get; set; }
        public string AGLotNo12p2 { get; set; }
        public string AGLotNo13p2 { get; set; }
        public string AGLotNo14p2 { get; set; }
        public string AGLotNo15p2 { get; set; }
        public string AGLotNo16p2 { get; set; }
        public string AGLotNo17p2 { get; set; }
        public string AGLotNo18p2 { get; set; }
        public string AGLotNo19p2 { get; set; }
        public string AGLotNo20p2 { get; set; }
        public string AGLotNo21p2 { get; set; }
        public string AGLotNo22p2 { get; set; }
        public string AGLotNo23p2 { get; set; }
        public string AGLotNo24p2 { get; set; }
        public string AGLotNo25p2 { get; set; }
        public string AGLotNo26p2 { get; set; }
        public string AGLotNo27p2 { get; set; }
        public string AGLotNo28p2 { get; set; }
        public string AGLotNo29p2 { get; set; }
        public string AGLotNo30p2 { get; set; }


        public string qrcodep2 { get; set; }
        public string qrcode1p2 { get; set; }
        public string qrcode2p2 { get; set; }
        public string qrcode3p2 { get; set; }
        public string qrcode4p2 { get; set; }
        public string qrcode5p2 { get; set; }
        public string qrcode6p2 { get; set; }
        public string qrcode7p2 { get; set; }
        public string qrcode8p2 { get; set; }
        public string qrcode9p2 { get; set; }
        public string qrcode10p2 { get; set; }
        public string qrcode11p2 { get; set; }
        public string qrcode12p2 { get; set; }
        public string qrcode13p2 { get; set; }
        public string qrcode14p2 { get; set; }
        public string qrcode15p2 { get; set; }
        public string qrcode16p2 { get; set; }
        public string qrcode17p2 { get; set; }
        public string qrcode18p2 { get; set; }
        public string qrcode19p2 { get; set; }
        public string qrcode20p2 { get; set; }
        public string qrcode21p2 { get; set; }
        public string qrcode22p2 { get; set; }
        public string qrcode23p2 { get; set; }
        public string qrcode24p2 { get; set; }
        public string qrcode25p2 { get; set; }
        public string qrcode26p2 { get; set; }
        public string qrcode27p2 { get; set; }
        public string qrcode28p2 { get; set; }
        public string qrcode29p2 { get; set; }
        public string qrcode30p2 { get; set; }

        public string rpmMixp2 { get; set; }
        public string rpmMix1p2 { get; set; }
        public string rpmMix2p2 { get; set; }
        public string rpmMix3p2 { get; set; }
        public string rpmMix4p2 { get; set; }
        public string rpmMix5p2 { get; set; }
        public string rpmMix6p2 { get; set; }
        public string rpmMix7p2 { get; set; }
        public string rpmMix8p2 { get; set; }
        public string rpmMix9p2 { get; set; }
        public string rpmMix10p2 { get; set; }
        public string rpmMix11p2 { get; set; }
        public string rpmMix12p2 { get; set; }
        public string rpmMix13p2 { get; set; }
        public string rpmMix14p2 { get; set; }
        public string rpmMix15p2 { get; set; }
        public string rpmMix16p2 { get; set; }
        public string rpmMix17p2 { get; set; }
        public string rpmMix18p2 { get; set; }
        public string rpmMix19p2 { get; set; }
        public string rpmMix20p2 { get; set; }
        public string rpmMix21p2 { get; set; }
        public string rpmMix22p2 { get; set; }
        public string rpmMix23p2 { get; set; }
        public string rpmMix24p2 { get; set; }
        public string rpmMix25p2 { get; set; }
        public string rpmMix26p2 { get; set; }
        public string rpmMix27p2 { get; set; }
        public string rpmMix28p2 { get; set; }
        public string rpmMix29p2 { get; set; }
        public string rpmMix30p2 { get; set; }

        public string totalp2 { get; set; }
        public string total1p2 { get; set; }
        public string total2p2 { get; set; }
        public string total3p2 { get; set; }
        public string total4p2 { get; set; }
        public string total5p2 { get; set; }
        public string total6p2 { get; set; }
        public string total7p2 { get; set; }
        public string total8p2 { get; set; }
        public string total9p2 { get; set; }
        public string total10p2 { get; set; }
        public string total11p2 { get; set; }
        public string total12p2 { get; set; }
        public string total13p2 { get; set; }
        public string total14p2 { get; set; }
        public string total15p2 { get; set; }
        public string total16p2 { get; set; }
        public string total17p2 { get; set; }
        public string total18p2 { get; set; }
        public string total19p2 { get; set; }
        public string total20p2 { get; set; }
        public string total21p2 { get; set; }
        public string total22p2 { get; set; }
        public string total23p2 { get; set; }
        public string total24p2 { get; set; }
        public string total25p2 { get; set; }
        public string total26p2 { get; set; }
        public string total27p2 { get; set; }
        public string total28p2 { get; set; }
        public string total29p2 { get; set; }
        public string total30p2 { get; set; }



        public string Stock1p2 { get; set; }
        public string Stock2p2 { get; set; }
        public string Stock3p2 { get; set; }
        public string Stock4p2 { get; set; }
        public string Stock5p2 { get; set; }
        public string Stock6p2 { get; set; }
        public string Stock7p2 { get; set; }
        public string Stock8p2 { get; set; }
        public string Stock9p2 { get; set; }
        public string Stock10p2 { get; set; }
        public string Stock11p2 { get; set; }
        public string Stock12p2 { get; set; }
        public string Stock13p2 { get; set; }
        public string Stock14p2 { get; set; }
        public string Stock15p2 { get; set; }
        public string Stock16p2 { get; set; }
        public string Stock17p2 { get; set; }
        public string Stock18p2 { get; set; }
        public string Stock19p2 { get; set; }
        public string Stock20p2 { get; set; }
        public string Stock21p2 { get; set; }
        public string Stock22p2 { get; set; }
        public string Stock23p2 { get; set; }
        public string Stock24p2 { get; set; }
        public string Stock25p2 { get; set; }
        public string Stock26p2 { get; set; }
        public string Stock27p2 { get; set; }
        public string Stock28p2 { get; set; }
        public string Stock29p2 { get; set; }
        public string Stock30p2 { get; set; }
    }


    public class ProgressReport
    {
        public int PercentComplete { get; set; }

    }
}

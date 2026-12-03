using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.IO;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data;
using System.Xml.Serialization;

namespace DB_MixPage
{
    class Globalcass
    {
        public string PathState = Path.GetDirectoryName(Application.ExecutablePath) + "\\SaveState\\";
        public string PathLog = Path.GetDirectoryName(Application.ExecutablePath) + "\\Log\\";

        public void SaveLog(string str)
        {
            string t = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss:fff");

            if (!Directory.Exists(PathLog))
            {
                Directory.CreateDirectory(PathLog);
                File.Create(PathLog + "LogProcess.log").Close();
            }
            if (!File.Exists(PathLog + "LogProcess.log"))
            {
                File.Create(PathLog + "LogProcess.log").Close();
            }
            using (StreamWriter sw = new StreamWriter(PathLog + "LogProcess.log", true))
            {
                sw.WriteLine(t + "  : " + str);
                sw.Close();
            }
        }

        public void SaveLog2(string str)
        {
            string t = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss:fff");

            if (!Directory.Exists(PathLog))
            {
                Directory.CreateDirectory(PathLog);
                File.Create(PathLog + "LogProcess2.log").Close();
            }
            if (!File.Exists(PathLog + "LogProcess2.log"))
            {
                File.Create(PathLog + "LogProcess2.log").Close();
            }
            using (StreamWriter sw = new StreamWriter(PathLog + "LogProcess2.log", true))
            {
                sw.WriteLine(t + "  : " + str);
                sw.Close();
            }
        }

        public void SaveErrLog(string str)
        {
            string t = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss:fff");

            if (!Directory.Exists(PathLog))
            {
                Directory.CreateDirectory(PathLog);
                File.Create(PathLog + "ErrorLog.log").Close();
            }
            if (!File.Exists(PathLog + "ErrorLog.log"))
            {
                File.Create(PathLog + "ErrorLog.log").Close();
            }
            using (StreamWriter sw = new StreamWriter(PathLog + "ErrorLog.log", true))
            {
                sw.WriteLine(t + "  : " + str);
                sw.Close();
            }
        }

        public void SaveErrLog2(string str)
        {
            string t = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss:fff");

            if (!Directory.Exists(PathLog))
            {
                Directory.CreateDirectory(PathLog);
                File.Create(PathLog + "ErrorLog2.log").Close();
            }
            if (!File.Exists(PathLog + "ErrorLog2.log"))
            {
                File.Create(PathLog + "ErrorLog2.log").Close();
            }
            using (StreamWriter sw = new StreamWriter(PathLog + "ErrorLog2.log", true))
            {
                sw.WriteLine(t + "  : " + str);
                sw.Close();
            }
        }

        public void WriteXML(string fname, object obj)
        {
            if (!Directory.Exists(PathState))
            {
                Directory.CreateDirectory(PathState);
            }
            StreamWriter sw = new StreamWriter(PathState + fname + ".xml");
            XmlSerializer xml = new XmlSerializer(obj.GetType());
            xml.Serialize(sw, obj);
            sw.Close();
        }

        public void WriteXML2(string fname, object obj)
        {
            if (!Directory.Exists(PathState))
            {
                Directory.CreateDirectory(PathState);
            }
            StreamWriter sw = new StreamWriter(PathState + fname + ".xml");
            XmlSerializer xml = new XmlSerializer(obj.GetType());
            xml.Serialize(sw, obj);
            sw.Close();
        }


        public string QRCode { get; set; }
        public string QRCode2 { get; set; }
    }
}

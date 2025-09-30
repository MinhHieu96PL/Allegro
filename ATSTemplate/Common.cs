using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ATSTemplate
{
    public enum Status
    {
        READY,
        TESTING,
        FAIL,
        PASS,
        WARNING
    }
    public enum TestMode
    {
        Production,
        Debug,
        RMA,
        RELIABILITY
    }

    public enum LogType
    {
        LOG,
        DUT,
        FIXTURE,
        PC,
        GOLDEN
    }

    public enum SFCS_mode
    {
        ON,
        OFF
    }

    public struct DUT
    {
        public string sn { get; set; }
        public string mlbsn { get; set; }
        public string ethernetmac { get; set; }
        public string type { get; set; }
        public string mo { get; set; }
        public string IP { get; set; }
        public string ver { get; set; }
    }

    public class Golden
    {
        public string sn = "";
        public string mblsn = "";
        public string mac = "";
    }

    public class Common
    {
        private Form1 ats;
        public Common(Form1 _ats)
        {
            this.ats = _ats;
        }
        public string ParseIQLog(string logPath, ref string error)
        {
            try
            {
                error = "";
                ats.waive_6g = false;
                StringBuilder builder = new StringBuilder();
                if (!File.Exists(logPath))
                {
                    error = "File not exists !";
                    return "";
                }

                using (StreamReader sr = new StreamReader(logPath))
                {
                    string line = "";
                    int num = 1;
                    string key = "";
                    List<string> list = new List<string>();

                    while (!sr.EndOfStream)
                    {
                        line = sr.ReadLine();

                        if (line.StartsWith("Tester 1 SN: "))
                        {
                            line = "Tester 1 SN: " + ats.IQ_SN;
                        }
                        if (line.Contains("[Failed]"))
                        {
                            if(line.Contains("21.RX_CALIBRATION"))
                            {
                                if (ats.waive_6g_flag == 1)
                                {
                                    ats.AddLog("\r\n============= 6G RX_CALIBRATION => WAIVE ITEM =============\r\n");
                                    ats.waive_6g = true;
                                }
                            }
                            else
                            {
                                if (ats.waive_6g_flag == 1 && key == "21.RX_CALIBRATION")
                                {
                                    ats.AddLog("\r\n============= 6G RX_CALIBRATION FAIL => WAIVE ITEM =============\r\n");
                                    ats.waive_6g = true;
                                }
                                else if (ats.IQFailKey == "")
                                {
                                    ats.IQFailKey = key;
                                }
                            }
                        }

                        builder.Append(line + "\r\n");

                        if (line.StartsWith(num + ".") && line.Contains("__________"))
                        {
                            num++;
                            if (key != "")
                            {
                                ats.IQLog.Add(key, list);
                                ats.AddLog(key);
                            }

                            list = new List<string>();
                            key = line.Substring(0, line.IndexOf("__________")).Trim();
                            list.Add(line);
                            ats.IQEndItem = key;

                        }
                        else if (line.Contains(" *************"))
                        {
                            num++;
                            if (key != "SUMMARY")
                            {
                                ats.IQLog.Add(key, list);
                                ats.AddLog(key);
                                list = new List<string>();
                            }
                            list.Add(line);
                            key = "SUMMARY";
                        }
                        else
                        {
                            list.Add(line);
                        }
                    }
                    ats.IQLog.Add(key, list);

                }

                return builder.ToString();
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return "";
            }
        }

        public string GetStringByRegex(string source, string sregex)
        {
            try
            {
                Regex regex = new Regex(sregex);
                Match m = regex.Match(source);
                return m.Value;
            }
            catch (Exception ex)
            {
                return "";
            }

        }

        public Dictionary<string, double[]> ReadPathLoss(string file, ref string error)
        {
            error = "";
            Dictionary<string, double[]> pathLoss = new Dictionary<string, double[]>();
            try
            {
                string[] lines = File.ReadAllLines(file);
                foreach (string line in lines)
                {
                    string[] items = line.Split(',');
                    if (items.Length <= 1)
                    {
                        continue;
                    }
                    double[] values = new double[items.Length - 1];
                    for (int i = 1; i < items.Length; i++)
                    {
                        values[i - 1] = double.Parse(items[i], CultureInfo.InvariantCulture);
                    }

                    pathLoss.Add(items[0], values);
                }
                return pathLoss;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return null;
            }
        }

        public bool UpdatePathLoss(Dictionary<string, double[]> PathLoss, string file, ref string error)
        {
            try
            {
                List<string> lines = new List<string>();
                foreach (string key in PathLoss.Keys)
                {
                    string line = key;
                    double[] value = PathLoss[key];
                    for (int i = 0; i < value.Length; i++)
                    {
                        line += "," + value[i];
                    }

                    lines.Add(line);
                }

                File.WriteAllLines(file, lines.ToArray());

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        public bool UpdatePathLoss(Dictionary<string, string> PathLoss, string file, ref string error)
        {
            try
            {
                List<string> lines = new List<string>();
                foreach (string key in PathLoss.Keys)
                {
                    string line = key + "," + PathLoss[key];
                    lines.Add(line);
                    ats.AddLog(line);
                }

                File.WriteAllLines(file, lines.ToArray());

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        public bool checkIQRun(string path, string end, int timeout)
        {
            StreamReader reader = null;
            FileStream fs = null;
            try
            {
                if (File.Exists(path))
                {
                    fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                    reader = new StreamReader(fs);
                    string line = "";
                    int time = 0;
                    int num = 1;
                    int max = timeout * 20;
                    int itemnum = 1;
                    string key = "";
                    List<string> list = new List<string>();
                    //int enditem = Convert.ToInt32(end.Substring(0, end.IndexOf(".")));
                    //while (time < max && itemnum <= enditem)
                    while (time < max)
                    {
                        line = reader.ReadLine();

                        if (string.IsNullOrEmpty(line))
                        {
                            time++;
                            Thread.Sleep(50);
                            continue;
                        }
                        
                        //if (line.Contains("[Failed]"))
                        //{
                        //    ats.AddLog(line);
                        //    return false;
                        //}
                        time = 0;
                        if (line.StartsWith(itemnum + ".") && line.Contains("________"))
                        {
                            num++;
                            itemnum++;
                            if (key != "")
                            {
                                ats.IQLog.Add(key, list);
                            }

                            list = new List<string>();
                            key = line.Substring(0, line.IndexOf("__________")).Trim();
                            ats.AddLog(key);
                            list.Add(line);
                            ats.IQEndItem = key;

                            //string item = line.Substring(0, line.IndexOf("______")).Trim();
                            //ats.AddLog(item);
                            //if (key == end)
                            //{
                            //    return true;
                            //}
                        }
                        else if (line.Contains(" *************"))
                        {
                            num++;
                            if (key != "SUMMARY")
                            {
                                ats.IQLog.Add(key, list);
                                ats.AddLog(key);
                                list = new List<string>();
                            }
                            list.Add(line);
                            key = "SUMMARY";
                        }
                        else
                        {
                            list.Add(line);
                        }
                        if (line.Contains(end))
                        {
                            ats.AddLog("Found End key : " + end);
                            return true;
                        }
                    }
                }
                else
                {
                    ats.AddLog(path + " don't exists !");
                    return false;
                }
            }
            catch (Exception ex)
            {
                ats.AddLog("checkIQRun have exception..");
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fs.Close();
                reader.Close();
            }
            ats.AddLog("Over time no found End item : " + end);
            return false;
        }
        //public bool checkIQRun2(string path, string end, int timeout)
        //{
        //    StreamReader reader = null;
        //    FileStream fs = null;
        //    try
        //    {
        //        if (File.Exists(path))
        //        {
        //            fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        //            reader = new StreamReader(fs);
        //            string line = "";
        //            int time = 0;
        //            int max = timeout * 1000;
        //            List<string> list = new List<string>();
        //            //int enditem = Convert.ToInt32(end.Substring(0, end.IndexOf(".")));
        //            //while (time < max && itemnum <= enditem)
        //            while (time < max)
        //            {
        //                time++;
        //                line = reader.ReadLine();

        //                if (string.IsNullOrEmpty(line))
        //                {
        //                    continue;
        //                }
        //                if (line.Contains(end))
        //                {
        //                    ats.AddLog("Found End key : " + end);
        //                    return true;
        //                }
        //            }
        //        }
        //        else
        //        {
        //            ats.AddLog(path + " don't exists !");
        //            return false;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        ats.AddLog(ex.Message);
        //    }
        //    finally
        //    {
        //        fs.Close();
        //        reader.Close();
        //    }
        //    ats.AddLog("Over time no found End item : " + end);
        //    return false;
        //}
        public bool checkIQRun2(string path, string end, int timeout)
        {
            try
            {
                if (!File.Exists(path))
                {
                    ats.AddLog(path + " doesn't exist!");
                    return false;
                }

                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (StreamReader reader = new StreamReader(fs))
                {
                    string line;
                    var sw = Stopwatch.StartNew();

                    while (sw.ElapsedMilliseconds < timeout * 1000)
                    {
                        line = reader.ReadLine();

                        // Nếu chưa có dòng mới, tạm nghỉ chút rồi tiếp tục đọc
                        if (string.IsNullOrEmpty(line))
                        {
                            Thread.Sleep(10); // tránh CPU 100%
                            continue;
                        }

                        if (line.Contains(end))
                        {
                            ats.AddLog("Found End key: " + end);
                            return true;
                        }
                    }
                }

                ats.AddLog("Timeout: Not found End key: " + end);
                return false;
            }
            catch (Exception ex)
            {
                ats.AddLog("Exception in checkIQRun2: " + ex.Message);
                return false;
            }
        }

        public bool checkIQRun_Sweep(string path, string end, int timeout)
        {
            StreamReader reader = null;
            FileStream fs = null;
            try
            {
                if (File.Exists(path))
                {
                    fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                    reader = new StreamReader(fs);
                    string line = "";
                    int time = 0;
                    int num = 1;
                    int max = timeout * 20;
                    int itemnum = 64;
                    string key = "";
                    ats.IQLog  = new Dictionary<string, List<string>>();
                    List<string> list = new List<string>();
                    //int enditem = Convert.ToInt32(end.Substring(0, end.IndexOf(".")));
                    //while (time < max && itemnum <= enditem)
                    while (time < max)
                    {
                        line = reader.ReadLine();

                        if (string.IsNullOrEmpty(line))
                        {
                            time++;
                            Thread.Sleep(50);
                            continue;
                        }

                        //if (line.Contains("[Failed]"))
                        //{
                        //    ats.AddLog(line);
                        //    return false;
                        //}
                        time = 0;
                        if (line.StartsWith(itemnum + ".") && line.Contains("________"))
                        {
                            num++;
                            itemnum++;
                            if (key != "")
                            {
                                ats.IQLog.Add(key, list);
                            }

                            list = new List<string>();
                            key = line.Substring(0, line.IndexOf("__________")).Trim();
                            ats.AddLog(key);
                            list.Add(line);
                            ats.IQEndItem = key;

                            //string item = line.Substring(0, line.IndexOf("______")).Trim();
                            //ats.AddLog(item);
                            //if (key == end)
                            //{
                            //    return true;
                            //}
                        }
                        else if (line.Contains(" *************"))
                        {
                            num++;
                            if (key != "SUMMARY")
                            {
                                ats.IQLog.Add(key, list);
                                ats.AddLog(key);
                                list = new List<string>();
                            }
                            list.Add(line);
                            key = "SUMMARY";
                        }
                        else
                        {
                            list.Add(line);
                        }
                        if (line.Contains(end))
                        {
                            ats.AddLog("Found End key : " + end);
                            return true;
                        }
                    }
                }
                else
                {
                    ats.AddLog(path + " don't exists !");
                    return false;
                }
            }
            catch (Exception ex)
            {
                ats.AddLog("checkIQRun have exception..");
                ats.AddLog(ex.Message);
            }
            finally
            {
                fs.Close();
                reader.Close();
            }
            ats.AddLog("Over time no found End item : " + end);
            return false;
        }
    }
}

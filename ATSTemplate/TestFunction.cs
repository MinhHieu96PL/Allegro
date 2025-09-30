using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Newtonsoft.Json.Linq;
using Sona;
using System.Management;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Diagnostics;
using MySqlX.XDevAPI.Relational;
using System.Net.NetworkInformation;
using Excel = Microsoft.Office.Interop.Excel;
using System.IO.Ports;

namespace ATSTemplate
{
    public class TestFunction
    {
        private Form1 ats;
        private DOS dos = new DOS();
        private Telnet telnet = new Telnet();
        private Telnet telnet_gd = new Telnet();
        private MSerialPort fix = new MSerialPort();
        private MSerialPort dut = new MSerialPort();
        private Common common;

        private const UInt32 WM_CLOSE = 0x0010;

        [DllImport("user32.dll", EntryPoint = "FindWindow", SetLastError = true)]
        private static extern IntPtr FindWindowByCaption(IntPtr ZeroOnly, string lpWindowName);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessage(IntPtr hWnd, UInt32 Msg, IntPtr wParam, IntPtr lParam);

        public TestFunction(Form1 _ats)
        {
            ats = _ats;
            common = new Common(_ats);
            telnet.DataReceived += Telnet_DataReceived;
            fix.DataReceived += Fix_DataReceived;
            dut.DataReceived += Dut_DataReceived;
            telnet_gd.DataReceived += Telnet_gd_DataReceived;
        }

        private void Telnet_gd_DataReceived(object sender, MyEventArgs e)
        {
            AddLog(e.Received, LogType.GOLDEN);
        }

        private void Dut_DataReceived(object sender, MyEventArgs e)
        {
            AddLog(e.Received, LogType.DUT);
        }

        private void Fix_DataReceived(object sender, MyEventArgs e)
        {
            AddLog(e.Received, LogType.FIXTURE);
        }

        private void Telnet_DataReceived(object sender, MyEventArgs e)
        {
            AddLog(e.Received, LogType.DUT);
        }

        private string ChangeMACformat(string mac)
        {
            string regex = "(.{2})(.{2})(.{2})(.{2})(.{2})(.{2})";
            string replace = "$1:$2:$3:$4:$5:$6";
            string sNewMac = Regex.Replace(mac, regex, replace);

            return sNewMac;
        }
        public bool GetMacFromShopFloor(int i)
        {
            try
            {
                ats.ListItems[i].TestValue = "";
                if (!string.IsNullOrEmpty(ats.testDUT.ethernetmac))
                {
                    ats.ListItems[i].TestValue = ChangeMACformat(ats.testDUT.ethernetmac).ToLower();
                }
                ats.AddLog("get MAC = " + ats.ListItems[i].TestValue);
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {

            }

            return false;
        }
        public bool GetMOFromShopFloor(int i)
        {
            try
            {
                ats.ListItems[i].TestValue = "";
                if (ats.testDUT.mo != null)
                {
                    ats.ListItems[i].TestValue = ats.testDUT.mo;
                }
                ats.AddLog("get MO = " + ats.ListItems[i].TestValue);
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {

            }

            ats.ListItems[i].TestValue = "FAIL";
            return false;
        }
        public bool GenerateNodeFromBarcode(int i)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                ats.AddLog(ats.sfis_to_ui);
                ats.AddLog(ats.ui_to_sfis);
                ats.ListItems[i].TestValue = "PASS";
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {

            }

            return false;
        }

        public bool GetPNName(int i)
        {
            try
            {
                ats.ListItems[i].TestValue = ats._PN;
                ats.AddLog("Get PN Name = " + ats._PN);
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {

            }

            return false;
        }

        public bool Fixture_Control(int i)
        {
            try
            {
                ats.fixture_issue = false;
                ats.CLOSE_DOOR_FAIL = false;
                ats.DUT_NOT_PUTIN = false;
                ats.DOWN_FAIL = false;
                ats.MOTOR_IN_FAIL = false;

                ats.ListItems[i].TestValue = "FAIL";
                string received = "";
                string error = "";

                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }

                ats.AddLog("Open Fixture " + ats.ListItems[i].COM_Port + " PASS.");

                if (ats.ListItems[i].CUT0 == "1")
                {
                    string[] checkDUT_cmd = ats.ListItems[i].Diag_CMD.Split(':');
                    int c = Convert.ToInt32(ats.ListItems[i].Time_Out1);
                    while(c > 1)
                    {
                        c--;
                        if (c == 1)
                        {
                            ats.fixture_issue = true;
                            ats.DUT_NOT_PUTIN = true;
                            return false;
                        }
                        if (!fix.SendAndCheck_fix(checkDUT_cmd[0].Trim(), checkDUT_cmd[1].Trim(), ref received, ref error, 3))
                        {
                            Thread.Sleep(1000);
                            continue;
                        }
                        else
                        {
                            Thread.Sleep(500);
                            break;
                        }
                    }
                    Thread.Sleep(1000);
                }
                
                string[] cmd = ats.ListItems[i].Command.Trim().Split(',');
                for (int j = 0; j < cmd.Length; j++)
                {
                    string[] cmd2 = cmd[j].Split(':');
                    if (cmd2[1].Equals("#"))
                    {
                        fix.SendAndCheck_fix(cmd2[0].Trim(), "###", ref received, ref error, 1);
                        Thread.Sleep(1000);
                    }
                    else
                    {
                        if (!fix.SendAndCheck_fix(cmd2[0].Trim(), cmd2[1].Trim(), ref received, ref error, ats.ListItems[i].Time_Out))
                        {
                            ats.AddLog("Send " + cmd2[0] + " Fail !!!");
                            if (error != "")
                            {
                                AddLog(error);
                            }
                            if (!string.IsNullOrEmpty(received.Trim()))
                            {
                                if (ats._station == "MBFT" && cmd2[0].Contains("CLOSE"))
                                {
                                    if (received.Contains("CLOSE_DOOR_FAIL"))
                                    {
                                        ats.fixture_issue = true;
                                        ats.CLOSE_DOOR_FAIL = true;
                                    }
                                    if (received.Contains("DOWN_FAIL"))
                                    {
                                        ats.fixture_issue = true;
                                        ats.DOWN_FAIL = true;
                                    }
                                    if (received.Contains("MOTOR_IN_FAIL"))
                                    {
                                        ats.MOTOR_IN_FAIL = true;
                                    }
                                }
                                ats.ListItems[i].TestValue = received.Trim();
                            }
                            return false;
                        }
                    }
                }

                if (!string.IsNullOrEmpty(ats.ListItems[i].Command1))
                {
                    if (!fix.SendAndCheck_fix(ats.ListItems[i].Command1.Trim(), ats._station, ref received, ref error, ats.ListItems[i].Time_Out))
                    {
                        ats.AddLog("Send " + ats.ListItems[i].Command1 + " Fail !!!");
                        if (error != "")
                        {
                            AddLog(error);
                        }
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = received.Trim();
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();
            }

            return false;
        }

        public bool USB_ABSideTest(int i, int retry)
        {
            try
            {
                string received = "";
                string error = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");

                if (!dut.Open(ats.ListItems[i].COM_DUT, ats.ListItems[i].BaudRate_DUT, ref error))
                {
                    ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " FAIL !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " PASS !!!");

                if (retry > 0)
                {
                    string[] rcmd = ats.ListItems[i].Command1.Split(',');
                    for (int j = 0; j < rcmd.Length; j++)
                    {
                        if (!fix.SendAndCheck_fix(rcmd[j], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
                        {
                            if (error != "")
                            {
                                AddLog(error);
                            }
                            return false;
                        }
                        Thread.Sleep(200);
                    }
                }

                //dut.ReceiveDataFromRS232(ref received,ref error);
                //dut.Send("",ref error);
                string[] cmd = ats.ListItems[i].Command.Split(',');
                for (int j = 0; j < cmd.Length; j++)
                {
                    if (!fix.SendAndCheck_fix(cmd[j], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
                    {
                        if (error != "")
                        {
                            AddLog(error);
                        }
                        AddLog("Send " + cmd[j] + " FAIL");
                        return false;
                    }
                    Thread.Sleep(200);
                }
                received = "";

                if (!dut.ReceiveAndCheckLength(10, ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Received : " + received, LogType.DUT);
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();
                dut.Close();
            }

            return false;
        }
        private SerialPort serialPort;

        public bool OpenPort(string portName, int timeout = 2000)
        {
            try
            {
                serialPort = new SerialPort(portName, 115200, Parity.None, 8, StopBits.One)
                {
                    ReadTimeout = timeout,
                    WriteTimeout = timeout
                };

                serialPort.Open();
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog("Lỗi mở cổng COM: " + ex.Message);
                return false;
            }
        }

        public bool SendCommand(string command, out string response)
        {
            response = string.Empty;

            if (serialPort == null || !serialPort.IsOpen)
            {
                ats.AddLog("Cổng COM chưa được mở.");
                return false;
            }

            try
            {
                // Gửi command (thêm ký tự xuống dòng nếu cần)
                serialPort.WriteLine(command);

                // Đợi và đọc phản hồi
                response = serialPort.ReadLine();
                return true;
            }
            catch (Exception ex)
            {
                //ats.AddLog("Lỗi gửi/nhận dữ liệu: " + ex.Message);
                return false;
            }
        }

        public void ClosePort()
        {
            if (serialPort != null && serialPort.IsOpen)
            {
                serialPort.Close();
                serialPort.Dispose();
            }
        }
        public bool PowerControl_Allegro(int i, int retry)
        {
            try
            {
                string received = "";
                string error = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!OpenPort(ats.ListItems[i].COM_Port))
                {
                    ats.AddLog("Open COM Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");
                ats.AddLog(ats.ListItems[i].Command, LogType.FIXTURE);
                SendCommand(ats.ListItems[i].Command,out received);

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                ClosePort();
            }

            return false;
        }

        public bool OpenShort(int i, int retry)
        {
            string received = "";
            string error = "";
            try
            {
                ats.ListItems[i].TestValue = "-1";
                #region Open fixture COM
                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");
                #endregion

                #region Open DUT COM
                if (!dut.Open(ats.ListItems[i].COM_DUT, ats.ListItems[i].BaudRate_DUT, ref error))
                {
                    ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " FAIL !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " PASS !!!");
                #endregion

                #region On/Off power if this is retry
                if (retry > 0)
                {
                    string[] rcmd = ats.ListItems[i].Command1.Split(',');
                    for (int j = 0; j < rcmd.Length; j++)
                    {
                        if (!fix.SendAndCheck_fix(rcmd[j], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
                        {
                            if (error != "")
                            {
                                AddLog(error);
                            }
                            return false;
                        }
                        Thread.Sleep(200);
                    }
                }
                #endregion

                #region Login to Uboot
                //if (!dut.EnterUboot(ats.ListItems[i].Spec, ats.ListItems[i].KeyWord, ref received, ref error, ats.ListItems[i].Time_Out))
                //{
                //    ats.AddLog("Login uboot fail !!!");
                //    return false;
                //}
                #endregion

                #region Short TP7 - TP9
                //if (!fix.SendAndCheck_fix(ats.ListItems[i].Diag_CMD, "OK", ref received, ref error))
                //{
                //    ats.AddLog("Short TP7-TP9 FAIL !!!");
                //    return false;
                //}
                #endregion

                //Thread.Sleep(ats.ListItems[i].Time_Out1*1000);

                #region Read current

                double value = 0;
                double up = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].upper_limit, CultureInfo.InvariantCulture);
                double down = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit, CultureInfo.InvariantCulture);
                bool result = false;

                for (int v = 0; v < 3; v++)
                {
                    if (!fix.SendAndCheck_fix(ats.ListItems[i].Command, "TCURRENT", ref received, ref error, ats.ListItems[i].Time_Out))
                    {
                        ats.AddLog("Read fixture fail !!!");
                        continue;
                    }
                    string valueStr = received.Trim().Replace("TCURRENT=", "").Trim();

                    value = Math.Round(double.Parse(valueStr, CultureInfo.InvariantCulture) / 1000, 3);
                    ats.AddLog("Value " + value);
                    ats.AddLog("Current SPEC ( " + up + ", " + down + " )");
                    if (value <= up && value >= down)
                    {
                        ats.AddLog("Current PASS");
                        ats.ListItems[i].TestValue = value.ToString();
                        result = true;
                        break;
                    }

                    ats.AddLog("Retry Again ...");
                }

                if (!result)
                {
                    ats.AddLog("Current FAIL !!! ");
                    return false;
                }

                #endregion

                #region Open TP7 -TP9
                //if (!fix.SendAndCheck_fix(ats.ListItems[i].Diag_CMD1, "OK", ref received, ref error))
                //{
                //    ats.AddLog("Open TP7-TP9 FAIL !!!");
                //    return false;
                //}
                #endregion

                AddLog("Open Short PASS !!");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                #region Open TP7 -TP9
                //if (!fix.SendAndCheck_fix(ats.ListItems[i].Diag_CMD1, "OK", ref received, ref error))
                //{
                //    ats.AddLog("Open TP7-TP9 FAIL !!!");
                //}
                #endregion

                fix.Close();
                dut.Close();
            }

            return false;
        }

        public bool CheckWlanfw_fuse(int i, int retry)
        {
            string received = "";
            string error = "";
            try
            {
                ats.ListItems[i].TestValue = "FAIL";

                #region Open DUT COM
                if (!dut.Open(ats.ListItems[i].COM_DUT, ats.ListItems[i].BaudRate_DUT, ref error))
                {
                    ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " FAIL !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " PASS !!!");
                #endregion


                #region Login to Uboot
                if (!dut.EnterUboot(ats.ListItems[i].Spec, ats.ListItems[i].KeyWord, ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    ats.AddLog("Login uboot fail !!!");
                    //return false;
                    ats.ListItems[i].TestValue = "REVERT_LOCK";
                    return true;
                }
                #endregion

                if (!dut.SendAndCheck(ats.ListItems[i].Command, ats.ListItems[i].Spec, ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Check Wlanfw_fuse FAIL !!");
                    return false;
                }
                if (!received.Contains("OEM PK hash"))
                {
                    AddLog("Check Wlanfw_fuse FAIL !!");
                    return false;
                }
                string[] rec_line = received.Split('\n');
                foreach (string line in rec_line)
                {
                    if (line.Contains("OEM PK hash") && line.Contains(ats.ListItems[i].CUT0))
                    {
                        AddLog("Check Wlanfw_fuse FAIL !!");
                        return false;
                    }
                }
                if (!dut.SendAndCheck("reset", "", ref received, ref error))
                {
                    AddLog("Send reset FAIL !!");
                    return false;
                }
                Thread.Sleep(1000);
                AddLog("Check Wlanfw_fuse PASS !!");
                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                dut.Close();
            }

            return false;
        }

        public bool Wlanfw_fuse_enable(int i, int retry)
        {
            string received = "";
            string error = "";
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                string[] cmd = ats.ListItems[i].Diag_CMD.Split(',');
                string[] cmd1 = ats.ListItems[i].Diag_CMD1.Split(',');
                string[] cmd2 = ats.ListItems[i].Diag_CMD2.Split(',');
                string[] cmd3 = ats.ListItems[i].Diag_CMD3.Split(',');
                string[] cmd4 = ats.ListItems[i].Diag_CMD4.Split(',');

                #region Open DUT COM
                if (!dut.Open(ats.ListItems[i].COM_DUT, ats.ListItems[i].BaudRate_DUT, ref error))
                {
                    ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " FAIL !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " PASS !!!");
                #endregion


                #region Login to Uboot
                if (!dut.EnterUboot(ats.ListItems[i].Spec, ats.ListItems[i].KeyWord, ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    ats.AddLog("Login uboot fail !!!");
                    //return false;
                    ats.ListItems[i].TestValue = "REVERT_LOCK";
                    return true;
                }
                #endregion

                if (!dut.SendAndCheck(cmd[0], cmd[1], ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!");
                    return false;
                }
                if (!dut.SendAndCheck(cmd1[0], cmd1[1], ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!");
                    return false;
                }
                if (!dut.SendAndCheck(cmd2[0], cmd2[1], ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!");
                    return false;
                }
                if (!dut.SendAndCheck(cmd3[0], cmd3[1], ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!");
                    return false;
                }
                if (!dut.SendAndCheck(cmd4[0], cmd4[1], ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!");
                    return false;
                }
                dut.SendAndCheck("reset", "", ref received, ref error);

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                dut.Close();
            }

            return false;
        }

        private void AddLog(string log, LogType type)
        {
            ats.AddLog(log, type);
        }

        private void AddLog(string log)
        {
            ats.AddLog(log);
        }
        public bool ThermalShutdown_v(int i)
        {
            string received = "";
            string error = "";
            ats.ListItems[i].TestValue = "FAIL";
            string file = "ThermalShutdown.csv";
            string[] testOnOff = ats.ListItems[i].Diag_CMD.Trim().Split(',');
            string api_name = "";
            string api_values = "";
            bool api_status = false;
            bool status = true;

            try
            {
                Dictionary<string, string> tp_api = new Dictionary<string, string>();
                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");
                if (!fix.SendAndCheck_fix(testOnOff[0], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!!");
                    return false;
                }
                if (!File.Exists(file))
                {
                    AddLog("Don't have " + file + " !!");
                    return false;
                }
                string[] content = File.ReadAllLines(file);

                foreach (string line in content)
                {
                    if (line.Contains(','))
                    {
                        string[] str = line.Trim().Split(',');
                        if (str.Length >= 2)
                        {
                            tp_api.Add(str[0], str[1]);
                        }
                    }
                }
                string result = "";
                fix.ReceiveDataFromRS232(ref received, ref error);
                if (!fix.SendAndCheck_fix(ats.ListItems[i].Command, ":", ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!!");
                    return false;
                }
                result = received;
                if (!fix.SendAndCheck_fix(ats.ListItems[i].Command1, ";", ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command1 fail !!!");
                    return false;
                }
                result += received;
                received = result.Replace(":", "");
                string[] VoltageFix = received.Substring(0, received.IndexOf(";")).Split('\n');
                bool first = true;
                for (int j = 0; j < VoltageFix.Length; j++)
                {
                    if (!VoltageFix[j].Trim().StartsWith("TP"))
                    {
                        continue;
                    }
                    api_name = "";
                    api_values = "";
                    api_status = false;

                    string[] voltagevalueFix = VoltageFix[j].Trim().Split('=');
                    string tp = voltagevalueFix[0];
                    if (!tp_api.ContainsKey(tp))
                    {
                        //AddLog("Don't have " + tp);
                        continue;
                    }
                    api_name = tp_api[tp].ToString();
                    if (!ats.limits.limits.ContainsKey(api_name))
                    {
                        //AddLog("Don't have ApiName " + api_name);
                        continue;
                    }
                    else
                    {
                        //AddLog("ApiName " + api_name);
                    }
                    double up = double.Parse(ats.limits.limits[api_name].upper_limit, CultureInfo.InvariantCulture);
                    //double down = -999;
                    //if (!ats.limits.limits[api_name].lower_limit.Equals(""))
                    //{
                    //     down = double.Parse(ats.limits.limits[api_name].lower_limit, CultureInfo.InvariantCulture);
                    //}
                    api_values = voltagevalueFix[1].Trim();
                    double value = double.Parse(api_values, CultureInfo.InvariantCulture);
                    if (value > up)
                    {
                        AddLog("xxxxxxxxxxxxxxxxxxxxxxxxx");
                        AddLog("voltageName: " + api_name);
                        AddLog(api_name + "(," + up + ") : " + api_values);
                        api_status = false;
                        status = false;
                    }
                    else
                    {
                        AddLog(api_name + " ( ," + up + ") : " + api_values + " => Passed.");
                        api_status = true;
                    }
                    if (first)
                    {
                        first = false;
                        ats.AddToEeroAPI(api_name, api_status, api_values, i, true);
                    }
                    else
                    {
                        ats.AddToEeroAPI(api_name, api_status, api_values, i);
                    }
                }
                if (status)
                {
                    if (!fix.SendAndCheck_fix(testOnOff[1], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send command fail !!!");
                        return false;
                    }
                    AddLog(ats.ListItems[i].ItemName + " PASS.");
                    ats.ListItems[i].TestValue = "PASS";
                    return true;
                }

                AddLog(ats.ListItems[i].ItemName + " FAIL !!!");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();

            }
            return false;
        }

        public bool VoltageTest(int i)
        {
            string received = "";
            string error = "";
            ats.ListItems[i].TestValue = "FAIL";
            string file = "APIVoltage.csv";
            string api_name = "";
            string api_values = "";
            bool api_status = false;
            bool status = true;

            try
            {
                Dictionary<string, string> tp_api = new Dictionary<string, string>();
                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");

                if (!File.Exists("APIVoltage.csv"))
                {
                    AddLog("Don't have " + file + " !!");
                    return false;
                }

                string[] content = File.ReadAllLines(file);

                foreach (string line in content)
                {
                    if (line.Contains(','))
                    {
                        string[] str = line.Trim().Split(',');
                        if (str.Length >= 2)
                        {
                            tp_api.Add(str[0], str[1]);
                        }
                    }
                }

                string result = "";
                fix.ReceiveDataFromRS232(ref received, ref error);
                if (!fix.SendAndCheck_fix(ats.ListItems[i].Command, ":", ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!!");
                    return false;
                }
                result = received;
                if (!fix.SendAndCheck_fix(ats.ListItems[i].Command1, ";", ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command1 fail !!!");
                    return false;
                }

                result += received;
                received = result.Replace(":", "");
                string[] VoltageFix = received.Substring(0, received.IndexOf(";")).Split('\n');
                bool first = true;
                for (int j = 0; j < VoltageFix.Length; j++)
                {
                    if (!VoltageFix[j].Trim().StartsWith("TP"))
                    {
                        continue;
                    }
                    api_name = "";
                    api_values = "";
                    api_status = false;

                    string[] voltagevalueFix = VoltageFix[j].Trim().Split('=');
                    string tp = voltagevalueFix[0];
                    if (!tp_api.ContainsKey(tp))
                    {
                        AddLog("Don't have " + tp);
                        continue;
                    }
                    api_name = tp_api[tp].ToString();
                    if (!ats.limits.limits.ContainsKey(api_name))
                    {
                        AddLog("Don't have ApiName " + api_name);
                        continue;
                    }


                    double up = double.Parse(ats.limits.limits[api_name].upper_limit, CultureInfo.InvariantCulture);
                    double down = double.Parse(ats.limits.limits[api_name].lower_limit, CultureInfo.InvariantCulture);

                    api_values = voltagevalueFix[1].Trim();
                    double value = double.Parse(api_values, CultureInfo.InvariantCulture);
                    if (value > up || value < down)
                    {
                        AddLog("xxxxxxxxxxxxxxxxxxxxxxxxx");
                        AddLog("voltageName: " + api_name);
                        AddLog(api_name + " : value = " + api_values + " (" + down + "," + up + ")");
                        api_status = false;
                        status = false;
                    }
                    else
                    {
                        AddLog(api_name + " : Passed .");
                        api_status = true;
                    }

                    if (first)
                    {
                        first = false;
                        ats.AddToEeroAPI(api_name, api_status, api_values, i, true);
                    }
                    else
                    {
                        ats.AddToEeroAPI(api_name, api_status, api_values, i);
                    }

                }

                if (status)
                {
                    AddLog(ats.ListItems[i].ItemName + " PASS.");
                    ats.ListItems[i].TestValue = "PASS";
                    return true;
                }

                AddLog(ats.ListItems[i].ItemName + " FAIL !!!");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();

            }

            return false;
        }

        public bool ThermalShutdown(int i, int retry)
        {
            string received = "";
            string error = "";
            ats.ListItems[i].TestValue = "FAIL";
            string file = "APIVoltage.csv";
            Dictionary<string, double> tp_spec = new Dictionary<string, double>();
            string[] testOnOff = ats.ListItems[i].Diag_CMD.Trim().Split(',');
            bool rs = true;

            try
            {
                if (!File.Exists("APIVoltage.csv"))
                {
                    AddLog("Don't have " + file + " !!");
                    return false;
                }

                string[] content = File.ReadAllLines(file);

                foreach (string line in content)
                {
                    if (line.Contains(','))
                    {
                        string[] str = line.Trim().Split(',');
                        if (str.Length >= 3 && !line.Contains("thermal_shutdown") && !string.IsNullOrEmpty(str[2]))
                        {
                            double value = -1;
                            try
                            {
                                value = double.Parse(str[2], CultureInfo.InvariantCulture);
                            }
                            catch (Exception e)
                            {
                                AddLog(line.Trim());
                                AddLog("Fail to convert string " + str[2] + " to double !");
                                return false;
                            }
                            tp_spec.Add(str[0], value);
                        }
                    }
                }

                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");

                string result = "";
                fix.ReceiveDataFromRS232(ref received, ref error);
                if (!fix.SendAndCheck_fix(testOnOff[0], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command fail !!!");
                    return false;
                }
                int num = Convert.ToInt32(ats.ListItems[i].CUT0);
                for (int a = 0; a < num; a++)
                {
                    Thread.Sleep(ats.ListItems[i].Time_Out * 1000);
                    fix.SendAndCheck_fix(ats.ListItems[i].Command, ";", ref received, ref error, ats.ListItems[i].Time_Out);
                    result = received;
                    fix.SendAndCheck_fix(ats.ListItems[i].Command1, ";", ref received, ref error, ats.ListItems[i].Time_Out);
                    result += received;
                    string[] VoltageFix = result.Substring(0, result.IndexOf(";")).Split('\r');

                    for (int j = 0; j < VoltageFix.Length; j++)
                    {
                        string[] voltagevalueFix = VoltageFix[j].Trim().Split('=');
                        if (tp_spec.ContainsKey(voltagevalueFix[0]))
                        {
                            double value = double.Parse(voltagevalueFix[1].Trim(), CultureInfo.InvariantCulture);
                            double valueSpec = tp_spec[voltagevalueFix[0]];
                            AddLog(voltagevalueFix[0] + " value: " + value + " limit_max: " + valueSpec);

                            if (value >= valueSpec)
                            {
                                rs = false;
                            }
                        }
                    }

                    if (rs)
                    {
                        if (!fix.SendAndCheck_fix(testOnOff[1], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
                        {
                            AddLog("Send command fail !!!");
                            return false;
                        }
                        Thread.Sleep(1000);
                        ats.ListItems[i].TestValue = "PASS";
                        return true;
                    }
                }
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();
            }
            if (!fix.SendAndCheck_fix(testOnOff[1], "OK", ref received, ref error, ats.ListItems[i].Time_Out))
            {
                AddLog("Send command fail !!!");
                return false;
            }
            return false;
        }
        //static void ResetAsusNetworkAdapter()
        //{
        //    try
        //    {
        //        ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT * FROM Win32_NetworkAdapter WHERE Manufacturer LIKE '%nte%'");
        //        foreach (ManagementObject obj in searcher.Get())
        //        {
        //            string name = obj["Name"].ToString();
        //            string description = obj["Description"].ToString();

        //            // Disable the ASUS network adapter
        //            if (name.Contains("nte") || description.Contains("nte"))
        //            {
        //                obj.InvokeMethod("Disable", null);
        //                MessageBox.Show("disabled : " + name);
        //                Thread.Sleep(2000);
        //                obj.InvokeMethod("Enable", null);
        //                MessageBox.Show("enabled : " + name);
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show("Error: " + ex.Message);
        //    }
        //}
        string ping_received = "";
        string ping_received2 = "";
        public bool PING_IP(int i)
        {
            try
            {
                ping_received = "";
                string received = "";
                string error = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (ats.ListItems[i].CUT0 == "1")
                {
                    dos.DataReceived += Dos_DataReceived;
                    dos.ExecuteCMD_OutputReadLine(Application.StartupPath, "ping " + ats.testDUT.IP + " -t", ref error);

                    ProcessStartInfo psi = new ProcessStartInfo("arp", "-d")
                    {
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };
                    AddLog("Send : arp -d");

                    // Tạo một đối tượng Process và thực hiện lệnh
                    using (Process process = new Process { StartInfo = psi })
                    {
                        process.Start();
                        process.WaitForExit();
                    }
                    DateTime dt = DateTime.Now;
                    //while (dt.AddSeconds(ats.ListItems[i].Time_Out) > DateTime.Now)
                    //{
                    //    if (ping_received.Contains("ms TTL="))
                    //    {
                    //        AddLog("Ping " + ats.ListItems[i].DUT_IP + " PASS !");
                    //        ats.ListItems[i].TestValue = "PASS";
                    //        return true;
                    //    }
                    //    Thread.Sleep(100);
                    //}
                    for (int k = 0; k < ats.ListItems[i].Time_Out; k++)
                    {
                        if (k % 10 == 0)
                        {
                            AddLog("Send : arp -d");

                            // Tạo một đối tượng Process và thực hiện lệnh
                            using (Process process = new Process { StartInfo = psi })
                            {
                                process.Start();
                                process.WaitForExit();
                            }
                        }
                        if (ping_received.Contains("ms TTL="))
                        {
                            AddLog("Ping " + ats.testDUT.IP + " PASS !");
                            ats.ListItems[i].TestValue = "PASS";
                            return true;
                        }
                        Thread.Sleep(1000);
                    }
                    AddLog("Send : arp -d");

                    // Tạo một đối tượng Process và thực hiện lệnh
                    using (Process process = new Process { StartInfo = psi })
                    {
                        process.Start();
                        process.WaitForExit();
                    }
                    dt = DateTime.Now;
                    while (dt.AddSeconds(10) > DateTime.Now)
                    {
                        if (ping_received.Contains("ms TTL="))
                        {
                            AddLog("Ping " + ats.testDUT.IP + " PASS !");
                            ats.ListItems[i].TestValue = "PASS";
                            return true;
                        }
                        Thread.Sleep(100);
                    }
                    AddLog("Ping " + ats.testDUT.IP + " FAIL !");
                    return false;
                }
                else
                {
                    dos.DataReceived += Dos_DataReceived;
                    dos.ExecuteCMD_OutputReadLine(Application.StartupPath, "ping " + ats.ListItems[i].DUT_IP + " -t", ref error);

                    ProcessStartInfo psi = new ProcessStartInfo("arp", "-d")
                    {
                        UseShellExecute = false,
                        CreateNoWindow = true
                    };
                    AddLog("Send : arp -d");

                    // Tạo một đối tượng Process và thực hiện lệnh
                    using (Process process = new Process { StartInfo = psi })
                    {
                        process.Start();
                        process.WaitForExit();
                    }
                    DateTime dt = DateTime.Now;
                    //while (dt.AddSeconds(ats.ListItems[i].Time_Out) > DateTime.Now)
                    //{
                    //    if (ping_received.Contains("ms TTL="))
                    //    {
                    //        AddLog("Ping " + ats.ListItems[i].DUT_IP + " PASS !");
                    //        ats.ListItems[i].TestValue = "PASS";
                    //        return true;
                    //    }
                    //    Thread.Sleep(100);
                    //}
                    for (int k = 0; k < ats.ListItems[i].Time_Out; k++)
                    {
                        if (k % 10 == 0)
                        {
                            AddLog("Send : arp -d");

                            // Tạo một đối tượng Process và thực hiện lệnh
                            using (Process process = new Process { StartInfo = psi })
                            {
                                process.Start();
                                process.WaitForExit();
                            }
                        }
                        if (ping_received.Contains("ms TTL="))
                        {
                            AddLog("Ping " + ats.ListItems[i].DUT_IP + " PASS !");
                            ats.ListItems[i].TestValue = "PASS";
                            return true;
                        }
                        Thread.Sleep(1000);
                    }
                    AddLog("Send : arp -d");

                    // Tạo một đối tượng Process và thực hiện lệnh
                    using (Process process = new Process { StartInfo = psi })
                    {
                        process.Start();
                        process.WaitForExit();
                    }
                    dt = DateTime.Now;
                    while (dt.AddSeconds(10) > DateTime.Now)
                    {
                        if (ping_received.Contains("ms TTL="))
                        {
                            AddLog("Ping " + ats.ListItems[i].DUT_IP + " PASS !");
                            ats.ListItems[i].TestValue = "PASS";
                            return true;
                        }
                        Thread.Sleep(100);
                    }
                    AddLog("Ping " + ats.ListItems[i].DUT_IP + " FAIL !");
                    return false;
                }
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                dos.DataReceived -= Dos_DataReceived;
                dos.TerminateProcess();
                dos.KillTaskProcess("conhost");
                dos.KillTaskProcess("ping");
            }

            return false;
        }

        public bool eth_ping(int i)
        {
            try
            {
                ping_received = "";
                string received = "";
                string error = "";
                ats.ListItems[i].TestValue = "FAIL";
                string[] api_names = ats.ListItems[i].API_NAME.Trim().Split(',');

                dos.DataReceived += Dos_DataReceived;
                dos.ExecuteCMD_OutputReadLine(Application.StartupPath, "ping " + ats.ListItems[i].DUT_IP + " -t", ref error);
                DateTime dt = DateTime.Now;
                while (dt.AddSeconds(ats.ListItems[i].Time_Out) > DateTime.Now)
                {
                    if (ping_received.Contains("ms TTL="))
                    {
                        AddLog("Ping " + ats.ListItems[i].DUT_IP + " PASS !");
                        ats.ListItems[i].TestValue = "PASS";
                        ats.AddToEeroAPI(api_names[0], true, "PASS", i, true);
                        ats.AddToEeroAPI(api_names[1], true, "PASS", i, true);
                        return true;
                    }
                    Thread.Sleep(100);
                }

                AddLog("Ping " + ats.ListItems[i].DUT_IP + " FAIL !");
                ats.AddToEeroAPI(api_names[0], false, "FAIL", i, true);
                ats.AddToEeroAPI(api_names[1], false, "FAIL", i, true);
                return false;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                dos.DataReceived -= Dos_DataReceived;
                dos.TerminateProcess();
                dos.KillTaskProcess("conhost");
                dos.KillTaskProcess("ping");
            }

            return false;
        }

        private void Dos_DataReceived(object sender, MyEventArgs e)
        {
            AddLog(e.Received);
            ping_received += e.Received;
        }

        public bool UbootIDLE_I(int i)
        {
            string received = "";
            string error = "";
            double value = 0;
            try
            {
                ats.ListItems[i].TestValue = "0";
                double up = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].upper_limit, CultureInfo.InvariantCulture);
                double down = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit, CultureInfo.InvariantCulture);

                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");

                fix.ReceiveDataFromRS232(ref received, ref error);

                if (fix.SendAndCheck_fix(ats.ListItems[i].Command, "TCURRENT=", ref received, ref error, 1))
                {
                    value = double.Parse(received.Trim().Substring(received.IndexOf("=") + 1).Trim(), CultureInfo.InvariantCulture);
                    if (ats.limits.limits[ats.ListItems[i].ItemName].units.Equals("A"))
                    {
                        value = value / 1000;
                        ats.ListItems[i].TestValue = value.ToString();
                    }
                    AddLog(" Value: " + value + " ( " + down + "," + up + " )");
                }
                else
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !!!");
                }


                if (up < value)
                {
                    AddLog("TooHigh! Upper Limit : " + up + ", Value: " + value);
                    return false;
                }
                else if (value < down)
                {
                    AddLog("TooLow! Lower Limit: " + down + ", Value: " + value);
                    return false;
                }

                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();
            }

            return false;
        }

        public bool UbootIDLE_V(int i)
        {
            string received = "";
            string error = "";
            double value = 0;
            try
            {
                ats.ListItems[i].TestValue = "0";
                double up = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].upper_limit, CultureInfo.InvariantCulture);
                double down = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit, CultureInfo.InvariantCulture);

                #region Open FIX COM
                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");
                #endregion

                if (fix.SendAndCheck_fix(ats.ListItems[i].Command, ats.ListItems[i].Diag_CMD, ref received, ref error, 1))
                {
                    value = double.Parse(received.Trim().Substring(received.IndexOf("=") + 1).Trim(), CultureInfo.InvariantCulture);
                    ats.ListItems[i].TestValue = value.ToString();
                    AddLog(" Value: " + value + " ( " + down + "," + up + " )");
                }
                else
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !!!");
                }


                if (up < value)
                {
                    AddLog("TooHigh! Upper Limit : " + up + ", Value: " + value);
                    return false;
                }
                else if (value < down)
                {
                    AddLog("TooLow! Lower Limit: " + down + ", Value: " + value);
                    return false;
                }

                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();
            }

            return false;
        }

        public bool TelnetDUT(int i)
        {
            try
            {
                string received = "";
                string serial = "";
                string spec = ats.ListItems[i].Spec;
                ats.ListItems[i].TestValue = "FAIL";

                if (ats.ListItems[i].CUT0 == "1")
                {
                    if (!string.IsNullOrEmpty(ats.ListItems[i].Diag_CMD))
                    {
                        if (!telnet.LoginTelnet(ats.testDUT.IP, "23", ats.ListItems[i].Diag_CMD, "", ats.ListItems[i].Spec))
                        {
                            if (!telnet.LoginTelnet(ats.testDUT.IP, "23", ats.ListItems[i].Diag_CMD, "", "#"))
                            {
                                AddLog("Telnet to " + ats.testDUT.IP + " FAIL !!!");
                                return false;
                            }
                        }
                    }
                    else
                    {
                        if (!telnet.LoginTelnet(ats.testDUT.IP, "23", "", "", ats.ListItems[i].Spec))
                        {
                            AddLog("Telnet to " + ats.testDUT.IP + " FAIL !!!");
                            return false;
                        }
                    }

                    AddLog("Telnet to " + ats.testDUT.IP + " PASS !");

                    if (ats.SFCSmode == SFCS_mode.ON)
                    {
                        ats.ListItems[i].TestValue = "PASS";
                        AddLog("Telnet to " + ats.testDUT.IP + " PASS !");
                        return true;
                    }
                }
                else
                {
                    if (!string.IsNullOrEmpty(ats.ListItems[i].Diag_CMD))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", ats.ListItems[i].Diag_CMD, "", ats.ListItems[i].Spec))
                        {
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", ats.ListItems[i].Diag_CMD, "", "#"))
                            {
                                AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                return false;
                            }
                        }
                    }
                    else
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }

                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " PASS !");

                    if (ats.SFCSmode == SFCS_mode.ON)
                    {
                        ats.ListItems[i].TestValue = "PASS";
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " PASS !");
                        return true;
                    }
                }

                string cmd = ats.ListItems[i].Command + " serial";

                if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }
                if (!received.Contains("serial"))
                {
                    if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + cmd + " FAIL !");
                        return false;
                    }
                }
                string details = received.Split('\n')[1].Trim();


                if (details.StartsWith("serial="))
                {
                    serial = details.Substring(details.IndexOf("=") + 1).Trim();
                }

                if (string.IsNullOrEmpty(ats.testDUT.mlbsn) && string.IsNullOrEmpty(serial))
                {
                    ats.testDUT.mlbsn = serial;
                }

                if (string.IsNullOrEmpty(ats.testDUT.mlbsn))
                {
                    ats.testDUT.mlbsn = serial;
                }

                if (string.IsNullOrEmpty(ats.testDUT.sn))
                {
                    ats.testDUT.sn = serial;
                }

                ats.ListItems[i].TestValue = "PASS";
                AddLog("Telnet PASS.");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool SendCommandToDUT_Telnet(int i)
        {
            try
            {
                if (ats.ListItems[i].CUT0 == "1" && ats.testmode == TestMode.Debug)
                {
                    AddLog("Debug Mode, Skip this test .");
                    return true;
                }

                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " send command..");

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }
                
                List<string> cmd = new List<string>() { ats.ListItems[i].Diag_CMD, ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Diag_CMD2,
                ats.ListItems[i].Diag_CMD3,ats.ListItems[i].Diag_CMD4,ats.ListItems[i].Diag_CMD5,ats.ListItems[i].Diag_CMD6,
                ats.ListItems[i].Diag_CMD7,ats.ListItems[i].Diag_CMD8,ats.ListItems[i].Diag_CMD9,ats.ListItems[i].Diag_CMD10};

                for (int j = cmd.Count - 1; j >= 0; j--)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }
                foreach (string s in cmd)
                {
                    if (s.Contains("network restart"))
                    {
                        if (!telnet.SendAndCheck(s, "", ref received, ats.ListItems[i].Time_Out))
                        {
                            AddLog("Send " + s + " FAIL !");
                            return false;
                        }
                    }
                    else
                    {
                        if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                        {
                            if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                            {
                                AddLog("Send " + s + " FAIL !");
                                return false;
                            }
                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool BLE_Reset(int i, int retry)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                string[] cmd = ats.ListItems[i].Diag_CMD.Split(',');

                AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " send command..");
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                if (!telnet.SendAndCheck(cmd[0], cmd[1], ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd[0] + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool SendCommandToDUT_COM(int i)
        {
            try
            {
                string received = "";
                string error = "";
                string spec = ats.ListItems[i].Spec;
                if (!dut.Open(ats.ListItems[i].COM_DUT, ats.ListItems[i].BaudRate_DUT, ref error))
                {
                    ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " FAIL !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_DUT + " PASS !!!");

                List<string> cmdlist = new List<string>() { ats.ListItems[i].Diag_CMD, ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Diag_CMD2,
                ats.ListItems[i].Diag_CMD3,ats.ListItems[i].Diag_CMD4,ats.ListItems[i].Diag_CMD5,ats.ListItems[i].Diag_CMD6,
                ats.ListItems[i].Diag_CMD7,ats.ListItems[i].Diag_CMD8,ats.ListItems[i].Diag_CMD9,ats.ListItems[i].Diag_CMD10};

                for (int j = 0; j < cmdlist.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmdlist[j]))
                    {
                        cmdlist.RemoveAt(j);
                    }
                }

                foreach (string s in cmdlist)
                {
                    if (!dut.SendAndCheck(s, spec, ref received, ref error, ats.ListItems[i].Time_Out))
                    {
                        if (error != "")
                        {
                            AddLog(error);
                        }
                        AddLog("Send " + s + " FAIL !!!");
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                dut.Close();
            }

            return false;
        }

        public bool Nand_Badblocks(int i, int retry)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string spec = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }


                if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                int value = Convert.ToInt32(telnet.getMiddleString(received, "Total bad blocks:", spec).Trim());

                AddLog("Bad blocks found : " + value.ToString());

                int ll = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit);
                int ul = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].ItemName].upper_limit);

                AddLog($"Spec : ({ll},{ul}) ");

                if (ll <= value && value <= ul)
                {
                    ats.ListItems[i].TestValue = value.ToString();
                    AddLog("Check bad blocks PASS.");
                    return true;
                }
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckTestImageVersion(int i, int retry)
        {
            try
            {
                //if (ats.testmode == TestMode.Debug)
                //{
                //    AddLog("Debug Mode, Skip this test .");
                //    ats.ListItems[i].TestValue = "";
                //    return true;
                //}
                string cmd = ats.ListItems[i].Command;
                string spec = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "-1";

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }
                

                if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                //if (ats.testmode == TestMode.Debug)
                //{
                //    AddLog("Debug Mode, Skip this test .");
                //    ats.ListItems[i].TestValue = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit;
                //    return true;
                //}

                ats.ListItems[i].TestValue = telnet.getMiddleString(received, "image version:", "Product:").Trim();

                AddLog("Test Image Version : " + ats.ListItems[i].TestValue);
                ats.testDUT.ver = ats.ListItems[i].TestValue;
                string limit = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit;
                AddLog("Spec : " + limit);

                string[] limits = limit.Split('|');
                foreach (string s in limits)
                {
                    if (s.Trim() == ats.ListItems[i].TestValue)
                    {
                        return true;
                    }
                }

                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckBRV(int i, int retry)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string spec = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "-1";

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }
                

                if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = received.Replace(cmd,"").Replace(spec,"").Trim();

                AddLog("BRV Value : " + ats.ListItems[i].TestValue);
                
                string limit = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit;
                AddLog("Spec : " + limit);

                string[] limits = limit.Split('|');

                foreach (string s in limits)
                {
                    if (s.Trim() == ats.ListItems[i].TestValue)
                    {
                        return true;
                    }
                }

                return false;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool DD_SPEED(int i, int retry)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string spec = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                ats.dd_speed_1 = -1;
                ats.dd_speed_2 = -1;
                ats.dd_speed_3 = -1;

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }


                if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                {
                    
                }

                if (!received.Contains("MB/s"))
                {
                    if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                    {

                    }
                    if (!received.Contains("MB/s"))
                    {
                        AddLog("Can't send command");
                        return false;
                    }
                }

                Regex regex = new Regex(@"(\d+\.\d+)(?=MB/s)");
                MatchCollection matches = regex.Matches(received);

                if (matches.Count >= 3)
                {
                    ats.dd_speed_1 = double.Parse(matches[0].Value);
                    ats.dd_speed_2 = double.Parse(matches[1].Value);
                    ats.dd_speed_3 = double.Parse(matches[2].Value);

                    AddLog($"SPEED 1: {ats.dd_speed_1}");
                    AddLog($"SPEED 2: {ats.dd_speed_2}");
                    AddLog($"SPEED 3: {ats.dd_speed_3}");
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool SpeedEthValid(int i)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                string cmd = ats.ListItems[i].Command;
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;

                if (!telnet.SendAndCheck(cmd, spec, ref received, timeout))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                string value = telnet.getMiddleString(received.Trim(), "Speed:", "Mb/s").Trim();
                ats.ListItems[i].TestValue = value;
                string limit = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit;
                AddLog("Value : " + value);
                AddLog("Limit : " + limit);
                if (!value.Equals(limit))
                {
                    AddLog("Eth Speed Valid Fail !!!");
                    return false;
                }
                AddLog("Eth Speed Valid PASS.");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool SpeedEthValid_Loop(int i)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                int eth0_fail = 0;
                int eth1_fail = 0;
                int iloop = Convert.ToInt32(ats.ListItems[i].Command);
                string cmd1 = ats.ListItems[i].Diag_CMD;
                string cmd2 = ats.ListItems[i].Diag_CMD1;
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;

                for (int l = 0; l < iloop; l++)
                {
                    AddLog(">>>>>>>>>>>>>>> Time " + (l + 1) + " <<<<<<<<<<<<<<<");

                    ping_received = "";
                    int k = 100;
                    while (k > 0)
                    {
                        k--;
                        if (!dos.PingA(ats.ListItems[i].DUT_IP, 1, ref ping_received))
                        {
                            AddLog("Request timed out.");
                        }
                        else
                        {
                            AddLog("Ping success");
                            break;
                        }
                        Thread.Sleep(1000);
                    }

                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                    AddLog("Telnet success");
                    if (!string.IsNullOrEmpty(cmd1))
                    {
                        AddLog("*************** ETH0 ***************");
                        if (!telnet.SendAndCheck(cmd1, spec, ref received, timeout))
                        {
                            AddLog("Send " + cmd1 + " FAIL !");
                            eth0_fail++;
                        }
                        string value = telnet.getMiddleString(received.Trim(), "Speed:", "Mb/s").Trim();
                        string limit = "2500";
                        AddLog("Value : " + value);
                        AddLog("Limit : " + limit);
                        if (!value.Equals(limit))
                        {
                            AddLog("Eth Speed Valid Fail !!!");
                            eth0_fail++;
                        }
                        AddLog("Eth0 Speed Valid PASS.");
                    }
                    if (!string.IsNullOrEmpty(cmd2))
                    {
                        AddLog("*************** ETH1 ***************");
                        if (!telnet.SendAndCheck(cmd2, spec, ref received, timeout))
                        {
                            AddLog("Send " + cmd2 + " FAIL !");
                            eth1_fail++;
                        }
                        string value = telnet.getMiddleString(received.Trim(), "Speed:", "Mb/s").Trim();
                        string limit = "2500";
                        AddLog("Value : " + value);
                        AddLog("Limit : " + limit);
                        if (!value.Equals(limit))
                        {
                            AddLog("Eth Speed Valid Fail !!!");
                            eth1_fail++;
                        }
                        AddLog("Eth1 Speed Valid PASS.");
                    }
                    AddLog("reboot\r\nsleep 40s");
                    telnet.SendAndCheck("reboot", "", ref received, 1);
                    Thread.Sleep(40000);
                }
                AddLog("===================================");
                AddLog("Eth0 speed valid fail : " + eth0_fail + " times");
                AddLog("Eth1 speed valid fail : " + eth1_fail + " times");
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }
            return true;
        }
        public bool Loop_Temperature(int i)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                string cmd1 = ats.ListItems[i].Diag_CMD;
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;

                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                for (int l = 0; l < 24; l++)
                {
                    AddLog(">>>>>>>>>>>>>>> Time " + (l + 1) + " <<<<<<<<<<<<<<<");

                    if (!telnet.SendAndCheck(cmd1, spec, ref received, timeout))
                    {
                        AddLog("Send " + cmd1 + " FAIL !");
                        return false;
                    }
                    AddLog("Waiting 5 minutes...");
                    Thread.Sleep(300000);
                }
                ats.ListItems[i].TestValue = "PASS";
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }
            return true;
        }
        public bool Connect_SendCmd(int i)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                string cmd1 = ats.ListItems[i].Diag_CMD;
                string cmd2 = ats.ListItems[i].Diag_CMD1;
                string cmd3 = ats.ListItems[i].Diag_CMD2;
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;

                int k = 60;
                while (k > 0)
                {
                    k--;
                    if (!dos.PingA(ats.ListItems[i].DUT_IP, 1, ref ping_received))
                    {
                        AddLog("Request timed out.");
                    }
                    else
                    {
                        AddLog("Ping success");
                        break;
                    }
                }
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }
                AddLog("Telnet success");
                if (!telnet.SendAndCheck("cat /ini/internal/QCN9224_i.ini", ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (received.Contains("SINGLE_PHY_6G") && received.Contains("SINGLE_PHY_5G") && received.Contains("dp_reo_rings_map=0xF"))
                {
                    AddLog("Product already sent PHY command, no need to send again...");
                    ats.ListItems[i].TestValue = "PASS";
                    return true;
                }
                List<string> cmd = new List<string>() { ats.ListItems[i].Diag_CMD, ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Diag_CMD2,
                ats.ListItems[i].Diag_CMD3,ats.ListItems[i].Diag_CMD4,ats.ListItems[i].Diag_CMD5,ats.ListItems[i].Diag_CMD6,
                ats.ListItems[i].Diag_CMD7,ats.ListItems[i].Diag_CMD8,ats.ListItems[i].Diag_CMD9,ats.ListItems[i].Diag_CMD10};

                for (int j = 0; j < cmd.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }

                foreach (string s in cmd)
                {
                    if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + s + " FAIL !");
                        return false;
                    }
                }
                AddLog("reboot", LogType.DUT);
                if (!telnet.SendAndCheck("reboot", "", ref received, 1))
                {
                    AddLog("Send reboot FAIL !");
                    return false;
                }
                AddLog("Waitting DUT bottup..");
                Thread.Sleep(20000);
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }
            ats.ListItems[i].TestValue = "PASS";
            return true;
        }

        public bool Check_DUT_USB(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string spec = ats.ListItems[i].Spec;
                string api_name = ats.ListItems[i].API_NAME;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(cmd, spec, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                received = telnet.getMiddleString(received, cmd, spec).Trim();
                string model = received.Trim().Substring(0, received.IndexOf("FW")).Trim();
                string fw = received.Trim().Substring(received.IndexOf("FW")).Replace("\0", "").Trim();
                string model_spec = ats.limits.limits[api_name.Trim().Split(',')[0]].lower_limit;
                string fw_spec = ats.limits.limits[api_name.Trim().Split(',')[1]].lower_limit;

                AddLog("[SPEC] usb model : " + model_spec);
                AddLog("[SPEC] usb fw : " + fw_spec);
                if (!model_spec.Equals(model))
                {
                    ats.AddToEeroAPI(api_name.Trim().Split(',')[0], false, model, i, true);
                    return false;
                }

                ats.AddToEeroAPI(api_name.Trim().Split(',')[0], true, model, i, true);

                if (!fw_spec.Equals(fw))
                {
                    ats.AddToEeroAPI(api_name.Trim().Split(',')[1], false, fw, i);
                    return false;
                }

                ats.AddToEeroAPI(api_name.Trim().Split(',')[1], true, fw, i);

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckUBootVersion(int i)
        {
            try
            {
                if (ats.testDUT.type == "REVERT")
                {
                    AddLog("Product REVERT, Skip this test !");
                    return true;
                }
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                AddLog("[SPEC] " + ats.ListItems[i].Diag_CMD);

                string value = telnet.getMiddleString(received, "u-boot", "(").Trim();

                ats.ListItems[i].TestValue = value.Substring(0, value.IndexOf("-")).Trim();
                AddLog("Get Value = " + ats.ListItems[i].TestValue);
                if (!ats.ListItems[i].Diag_CMD.Equals(ats.ListItems[i].TestValue))
                {
                    return false;
                }

                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool CheckModelName(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = telnet.getMiddleString(received.Trim(), "=", prompt).Trim();

                string limits = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim();
                AddLog("[SPEC] " + ats.limits.limits[ats.ListItems[i].ItemName].lower_limit);
                if (!limits.Equals(ats.ListItems[i].TestValue))
                {
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        //Add check CPU Temperature for EVT 2023.01.30
        public bool CheckCPUTemperature(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";

                int ll = 0;
                int ul = 0;

                AddLog(ats.ListItems[i].API_NAME);

                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }
                int value = -99;
                string[] lines = received.Split('\n');
                foreach (string line in lines)
                {
                    if (line.Contains(ats.ListItems[i].CUT0))
                    {
                        value = Convert.ToInt32(telnet.getMiddleString(line, ats.ListItems[i].CUT0, "z").Trim());
                        break;
                    }
                }

                ats.ListItems[i].TestValue = value.ToString();

                AddLog("Value : " + value);

                if (ats.ListItems[i].API_NAME.Equals("temp_cpu_0"))
                {
                    ats.t_cpu_0 = value;
                }
                if (ats.ListItems[i].API_NAME.Equals("temp_cpu_3"))
                {
                    ats.t_cpu_3 = value;
                }

                if (!string.IsNullOrEmpty(ats.limits.limits[ats.ListItems[i].CUT1].lower_limit))
                {
                    ll = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].CUT1].lower_limit.Trim());
                }

                ul = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].CUT1].upper_limit.Trim());
                if (!string.IsNullOrEmpty(ats.limits.limits[ats.ListItems[i].CUT1].lower_limit))
                {
                    AddLog("[SPEC] (" + ll + "," + ul + ")");
                }
                else
                {
                    AddLog("[SPEC] (," + ul + ")");
                }
                if (ll > value || value > ul)
                {
                    return false;
                }
                if (!string.IsNullOrEmpty(ats.ListItems[i].GD_IP))
                {

                    if (!telnet_gd.LoginTelnet(ats.ListItems[i].GD_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet_gd.LoginTelnet(ats.ListItems[i].GD_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].GD_IP + " FAIL !!!");
                            return false;
                        }
                    }
                    AddLog("Telnet to GD : " + ats.ListItems[i].GD_IP + " PASS..");
                    if (!telnet_gd.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + cmd + " FAIL !");
                        return false;
                    }
                    int value_gd = -99;
                    string[] lines_gd = received.Split('\n');
                    foreach (string line in lines_gd)
                    {
                        if (line.Contains(ats.ListItems[i].CUT0))
                        {
                            value_gd = Convert.ToInt32(telnet.getMiddleString(line, ats.ListItems[i].CUT0, "z").Trim());
                            break;
                        }
                    }

                    AddLog("Golden Temperature : " + value_gd);
                }
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
                telnet_gd.LogoutTelnet();
            }

            return false;
        }
        public bool CheckWifiTemperature(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";

                int ll = 0;
                int ul = 0;

                AddLog(ats.ListItems[i].API_NAME);

                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }
                if (!string.IsNullOrEmpty(ats.ListItems[i].CUT2))
                {
                    if (received.Contains(ats.ListItems[i].CUT2))
                    {
                        AddLog("Temperature is NA -> Error");
                        return false;
                    }
                }

                int value = -99;
                string[] lines = received.Split('\n');
                foreach (string line in lines)
                {
                    if (line.Contains(ats.ListItems[i].CUT0))
                    {
                        value = Convert.ToInt32(line.Replace(ats.ListItems[i].CUT0, "").Trim());
                        break;
                    }
                }

                ats.ListItems[i].TestValue = value.ToString();

                AddLog("Value : " + value);

                if (ats.ListItems[i].API_NAME.Equals("temp_wifi5g_1"))
                {
                    ats.t_5g_0 = value;
                }
                if (ats.ListItems[i].API_NAME.Equals("temp_wifi5g_2"))
                {
                    ats.t_5g_3 = value;
                }
                if (ats.ListItems[i].API_NAME.Equals("temp_wifi6g_1"))
                {
                    ats.t_6g_0 = value;
                }
                if (ats.ListItems[i].API_NAME.Equals("temp_wifi6g_2"))
                {
                    ats.t_6g_3 = value;
                }
                if (ats.ListItems[i].API_NAME.Equals("temp_eth_0"))
                {
                    ats.t_eth_0 = value;
                }
                if (ats.ListItems[i].API_NAME.Equals("temp_eth_3"))
                {
                    ats.t_eth_3 = value;
                }

                if (!string.IsNullOrEmpty(ats.limits.limits[ats.ListItems[i].CUT1].lower_limit))
                {
                    ll = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].CUT1].lower_limit.Trim());
                }
                ul = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].CUT1].upper_limit.Trim());
                if (!string.IsNullOrEmpty(ats.limits.limits[ats.ListItems[i].CUT1].lower_limit))
                {
                    AddLog("[SPEC] (" + ll + "," + ul + ")");
                }
                else
                {
                    AddLog("[SPEC] (," + ul + ")");
                }
                if (ll > value || value > ul)
                {
                    return false;
                }
                if (!string.IsNullOrEmpty(ats.ListItems[i].GD_IP))
                {

                    if (!telnet_gd.LoginTelnet(ats.ListItems[i].GD_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet_gd.LoginTelnet(ats.ListItems[i].GD_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].GD_IP + " FAIL !!!");
                            return false;
                        }
                    }
                    AddLog("Telnet to GD : " + ats.ListItems[i].GD_IP + " PASS..");
                    if (!telnet_gd.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + cmd + " FAIL !");
                        return false;
                    }
                    int value_gd = -99;
                    string[] lines_gd = received.Split('\n');
                    foreach (string line in lines_gd)
                    {
                        if (line.Contains(ats.ListItems[i].CUT0))
                        {
                            value_gd = Convert.ToInt32(line.Replace(ats.ListItems[i].CUT0, "").Trim());
                            break;
                        }
                    }

                    AddLog("Golden Temperature : " + value_gd);
                }
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool CheckTemperature(int i, int retry)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                string[] api_names = ats.ListItems[i].API_NAME.Trim().Split(',');

                int cpu_ll = 0;
                int eth_ll = 0;
                int wifi5g_ll = 0;
                int wifi6g_ll = 0;

                int cpu_ul = 0;
                int eth_ul = 0;
                int wifi5g_ul = 0;
                int wifi6g_ul = 0;

                ats.ListItems[i].TestValue = "";
                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                if (received.Contains("read error") || received.Contains("timed out"))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                if (!received.Contains("A53SS"))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                int cpu_value = -99;
                int eth_value = -99;
                int wifi5g_value = -99;
                int wifi6g_value = -99;

                string[] lines = received.Split('\n');
                foreach (string line in lines)
                {
                    if (line.Contains("A53SS"))
                    {
                        for (int k = 0; k < api_names.Count(); k++)
                        {
                            if (api_names[k].Contains("temp_cpu"))
                            {
                                if (line.Contains("NA"))
                                {
                                    AddLog("Temperature is NA => Error");
                                    ats.AddToEeroAPI(api_names[k], false, "NA", i);
                                    return false;
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    cpu_ll = Convert.ToInt32(ats.limits.limits[api_names[k]].lower_limit.Trim());
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].upper_limit))
                                {
                                    cpu_ul = Convert.ToInt32(ats.limits.limits[api_names[k]].upper_limit.Trim());
                                }
                                cpu_value = Convert.ToInt32(telnet.getMiddleString(line, "A53SS", "z").Trim());
                                if (cpu_ll != 0)
                                {
                                    AddLog(api_names[k] + " => Value: " + cpu_value + " (" + cpu_ll + "," + cpu_ul + ")");
                                }
                                else
                                {
                                    AddLog(api_names[k] + " => Value: " + cpu_value + " (," + cpu_ul + ")");
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    if (cpu_ll > cpu_value || cpu_value > cpu_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, cpu_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, cpu_value.ToString(), i);
                                        if (api_names[k].Equals("temp_cpu_0"))
                                        {
                                            ats.t_cpu_0 = cpu_value;
                                        }
                                        if (api_names[k].Equals("temp_cpu_2"))
                                        {
                                            ats.t_cpu_3 = cpu_value;
                                        }
                                    }
                                }
                                else
                                {
                                    if (cpu_value > cpu_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, cpu_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, cpu_value.ToString(), i);
                                        if (api_names[k].Equals("temp_cpu_0"))
                                        {
                                            ats.t_cpu_0 = cpu_value;
                                        }
                                        if (api_names[k].Equals("temp_cpu_2"))
                                        {
                                            ats.t_cpu_3 = cpu_value;
                                        }
                                    }
                                }
                                break;
                            }
                        }
                    }
                    if (line.Contains("GEPHY"))
                    {
                        for (int k = 0; k < api_names.Count(); k++)
                        {
                            if (api_names[k].Contains("temp_eth"))
                            {
                                if (line.Contains("NA"))
                                {
                                    AddLog("Temperature is NA => Error");
                                    ats.AddToEeroAPI(api_names[k], false, "NA", i);
                                    return false;
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    eth_ll = Convert.ToInt32(ats.limits.limits[api_names[k]].lower_limit.Trim());
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].upper_limit))
                                {
                                    eth_ul = Convert.ToInt32(ats.limits.limits[api_names[k]].upper_limit.Trim());
                                }
                                eth_value = Convert.ToInt32(telnet.getMiddleString(line, "GEPHY", "z").Trim());
                                if (eth_ll != 0)
                                {
                                    AddLog(api_names[k] + " => Value: " + eth_value + " (" + eth_ll + "," + eth_ul + ")");
                                }
                                else
                                {
                                    AddLog(api_names[k] + " => Value: " + eth_value + " (," + eth_ul + ")");
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    if (eth_ll > eth_value || eth_value > eth_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, eth_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, eth_value.ToString(), i);
                                        if (api_names[k].Equals("temp_eth_0"))
                                        {
                                            ats.t_eth_0 = eth_value;
                                        }
                                        if (api_names[k].Equals("temp_eth_2"))
                                        {
                                            ats.t_eth_3 = eth_value;
                                        }
                                    }
                                }
                                else
                                {
                                    if (eth_value > eth_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, eth_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, eth_value.ToString(), i);
                                        if (api_names[k].Equals("temp_eth_0"))
                                        {
                                            ats.t_eth_0 = eth_value;
                                        }
                                        if (api_names[k].Equals("temp_eth_2"))
                                        {
                                            ats.t_eth_3 = eth_value;
                                        }
                                    }
                                }
                                break;
                            }
                        }
                    }
                    if (line.Contains("wifi1"))
                    {
                        for (int k = 0; k < api_names.Count(); k++)
                        {
                            if (api_names[k].Contains("temp_wifi5g"))
                            {
                                if (line.Contains("NA"))
                                {
                                    AddLog("Temperature is NA => Error");
                                    ats.AddToEeroAPI(api_names[k], false, "NA", i);
                                    return false;
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    wifi5g_ll = Convert.ToInt32(ats.limits.limits[api_names[k]].lower_limit.Trim());
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].upper_limit))
                                {
                                    wifi5g_ul = Convert.ToInt32(ats.limits.limits[api_names[k]].upper_limit.Trim());
                                }
                                wifi5g_value = Convert.ToInt32(line.Replace("wifi1", "").Trim());
                                if (wifi5g_ll != 0)
                                {
                                    AddLog(api_names[k] + " => Value: " + wifi5g_value + " (" + wifi5g_ll + "," + wifi5g_ul + ")");
                                }
                                else
                                {
                                    AddLog(api_names[k] + " => Value: " + wifi5g_value + " (," + wifi5g_ul + ")");
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    if (wifi5g_ll > wifi5g_value || wifi5g_value > wifi5g_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, wifi5g_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, wifi5g_value.ToString(), i);
                                        if (api_names[k].Equals("temp_wifi5g_0"))
                                        {
                                            ats.t_5g_0 = wifi5g_value;
                                        }
                                        if (api_names[k].Equals("temp_wifi5g_1"))
                                        {
                                            ats.t_5g_3 = wifi5g_value;
                                        }
                                    }
                                }
                                else
                                {
                                    if (wifi5g_value > wifi5g_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, wifi5g_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, wifi5g_value.ToString(), i);
                                        if (api_names[k].Equals("temp_wifi5g_0"))
                                        {
                                            ats.t_5g_0 = wifi5g_value;
                                        }
                                        if (api_names[k].Equals("temp_wifi5g_1"))
                                        {
                                            ats.t_5g_3 = wifi5g_value;
                                        }
                                    }
                                }
                                break;
                            }
                        }
                    }
                    if (line.Contains("wifi0"))
                    {
                        for (int k = 0; k < api_names.Count(); k++)
                        {
                            if (api_names[k].Contains("temp_wifi2g"))
                            {
                                if (line.Contains("NA"))
                                {
                                    AddLog("Temperature is NA => Error");
                                    ats.AddToEeroAPI(api_names[k], false, "NA", i);
                                    return false;
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    wifi6g_ll = Convert.ToInt32(ats.limits.limits[api_names[k]].lower_limit.Trim());
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].upper_limit))
                                {
                                    wifi6g_ul = Convert.ToInt32(ats.limits.limits[api_names[k]].upper_limit.Trim());
                                }
                                wifi6g_value = Convert.ToInt32(line.Replace("wifi0", "").Trim());
                                if (wifi6g_ll != 0)
                                {
                                    AddLog(api_names[k] + " => Value: " + wifi6g_value + " (" + wifi6g_ll + "," + wifi6g_ul + ")");
                                }
                                else
                                {
                                    AddLog(api_names[k] + " => Value: " + wifi6g_value + " (," + wifi6g_ul + ")");
                                }
                                if (!string.IsNullOrEmpty(ats.limits.limits[api_names[k]].lower_limit))
                                {
                                    if (wifi6g_ll > wifi6g_value || wifi6g_value > wifi6g_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, wifi6g_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, wifi6g_value.ToString(), i);
                                        if (api_names[k].Equals("temp_wifi2g_0"))
                                        {
                                            ats.t_6g_0 = wifi6g_value;
                                        }
                                        if (api_names[k].Equals("temp_wifi2g_1"))
                                        {
                                            ats.t_6g_3 = wifi6g_value;
                                        }
                                    }
                                }
                                else
                                {
                                    if (wifi6g_value > wifi6g_ul)
                                    {
                                        ats.AddToEeroAPI(api_names[k], false, wifi6g_value.ToString(), i);
                                        return false;
                                    }
                                    else
                                    {
                                        ats.AddToEeroAPI(api_names[k], true, wifi6g_value.ToString(), i);
                                        if (api_names[k].Equals("temp_wifi2g_0"))
                                        {
                                            ats.t_6g_0 = wifi6g_value;
                                        }
                                        if (api_names[k].Equals("temp_wifi2g_1"))
                                        {
                                            ats.t_6g_3 = wifi6g_value;
                                        }
                                    }
                                }
                                break;
                            }
                        }
                    }
                }

                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool TempDeltaTest(int i)
        {
            try
            {
                int delta = -99;
                int ll = 0;
                int ul = 0;
                ats.ListItems[i].TestValue = "";

                if (ats.limits.limits[ats.ListItems[i].ItemName].test_name.Equals("TEMP_CPU_DELTA"))
                {
                    delta = ats.t_cpu_3 - ats.t_cpu_0;
                    AddLog("TEMP_CPU_0 : " + ats.t_cpu_0);
                    AddLog("TEMP_CPU_2 : " + ats.t_cpu_3);
                }
                if (ats.limits.limits[ats.ListItems[i].ItemName].test_name.Equals("TEMP_WIFI5G_DELTA"))
                {
                    delta = ats.t_5g_3 - ats.t_5g_0;
                    AddLog("TEMP_WIFI5G_1 : " + ats.t_5g_0);
                    AddLog("TEMP_WIFI5G_2 : " + ats.t_5g_3);
                }
                if (ats.limits.limits[ats.ListItems[i].ItemName].test_name.Equals("TEMP_WIFI2G_DELTA"))
                {
                    delta = ats.t_6g_3 - ats.t_6g_0;
                    AddLog("TEMP_WIFI2G_1 : " + ats.t_6g_0);
                    AddLog("TEMP_WIFI2G_2 : " + ats.t_6g_3);
                }
                if (ats.limits.limits[ats.ListItems[i].ItemName].test_name.Equals("TEMP_ETH_DELTA"))
                {
                    delta = ats.t_eth_3 - ats.t_eth_0;
                    AddLog("TEMP_ETH_0 : " + ats.t_eth_0);
                    AddLog("TEMP_ETH_2 : " + ats.t_eth_3);
                }

                ats.ListItems[i].TestValue = delta.ToString();
                AddLog("DELTA : " + delta);

                ll = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim());
                ul = Convert.ToInt32(ats.limits.limits[ats.ListItems[i].ItemName].upper_limit.Trim());
                AddLog("[SPEC] (" + ll + "," + ul + ")");

                if (ll > delta || delta > ul)
                {
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {

            }

            return false;
        }
        public bool CheckQSDKver(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = telnet.getMiddleString(received.Trim(), "QSDK:", "Build time").Trim();

                string limits = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim();
                AddLog("[SPEC]: " + ats.limits.limits[ats.ListItems[i].ItemName].lower_limit);
                if (!limits.Equals(ats.ListItems[i].TestValue))
                {
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }
            return false;
        }

        public bool HWVerCheck(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = telnet.getMiddleString(received.Trim(), cmd, prompt).Trim();

                string[] limits = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim().Split('|');
                AddLog("[SPEC] " + ats.limits.limits[ats.ListItems[i].ItemName].lower_limit);
                foreach (string limit in limits)
                {
                    if (limit.Equals(ats.ListItems[i].TestValue))
                    {
                        return true;
                    }
                }
                return false;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }
            return false;
        }

        public bool HWVerCheck_JPS4(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string spec = ats.ListItems[i].Command1;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = telnet.getMiddleString(received.Trim(), cmd, prompt).Trim();

                if (!spec.Contains(ats.ListItems[i].TestValue))
                {
                    MessageBox.Show("Dùng sai chương trình -> Autodl lại");
                    Environment.Exit(0);
                }
                else
                {
                    return true;
                }

                return false;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool CheckLEDModel(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = telnet.getMiddleString(received.Trim(), cmd, prompt).Trim();

                string[] limits = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim().Split('|');
                AddLog("[SPEC] " + ats.limits.limits[ats.ListItems[i].ItemName].lower_limit);
                foreach (string limit in limits)
                {
                    if (limit.Equals(ats.ListItems[i].TestValue))
                    {
                        return true;
                    }
                }

                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckPHYModel(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                string eth0_phy = "";
                string eth1_phy = "";
                string eth2_phy = "";
                string eth3_phy = "";
                //string eth4_phy = "";
                //string eth5_phy = "";

                string[] lines = received.Trim().Split('\n');
                foreach (string line in lines)
                {
                    if (line.Contains("eth0's PHY ID is 0x"))
                    {
                        eth0_phy = line.Substring(line.IndexOf("0x")).Trim();
                    }

                    if (line.Contains("eth1's PHY ID is 0x"))
                    {
                        eth1_phy = line.Substring(line.IndexOf("0x")).Trim();
                    }

                    if (line.Contains("eth2's PHY ID is 0x"))
                    {
                        eth2_phy = line.Substring(line.IndexOf("0x")).Trim();
                    }

                    if (line.Contains("eth3's PHY ID is 0x"))
                    {
                        eth3_phy = line.Substring(line.IndexOf("0x")).Trim();
                    }

                    //if (line.Contains("eth4's PHY ID is 0x"))
                    //{
                    //    eth4_phy = line.Substring(line.IndexOf("0x")).Trim();
                    //}
                    //if (line.Contains("eth5's PHY ID is 0x"))
                    //{
                    //    eth5_phy = line.Substring(line.IndexOf("0x")).Trim();
                    //}
                }

                ats.ListItems[i].TestValue = eth0_phy + "|" + eth1_phy + "|" + eth2_phy + "|" + eth3_phy;

                string[] limits = ats.ListItems[i].Diag_CMD.Trim().Split('|');
                AddLog("[SPEC] " + ats.ListItems[i].Diag_CMD.Trim());
                if (!eth0_phy.Equals(limits[0]))
                {
                    AddLog("Check PHY FAIL !!!");
                    return false;
                }

                if (!eth1_phy.Equals(limits[1]))
                {
                    AddLog("Check PHY FAIL !!!");
                    return false;
                }

                if (!eth2_phy.Equals(limits[2]))
                {
                    AddLog("Check PHY FAIL !!!");
                    return false;
                }

                if (!eth3_phy.Equals(limits[3]))
                {
                    AddLog("Check PHY FAIL !!!");
                    return false;
                }

                //if (!eth4_phy.Equals(limits[4]))
                //{
                //    AddLog("Check PHY FAIL !!!");
                //    return false;
                //}

                //if (!eth5_phy.Equals(limits[5]))
                //{
                //    AddLog("Check PHY FAIL !!!");
                //    return false;
                //}

                AddLog("Check PHY PASS");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckPHYStatus(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                AddLog("Spec 1 : " + ats.ListItems[i].Diag_CMD);
                AddLog("Spec 2 : " + ats.ListItems[i].Diag_CMD1);

                if (!received.Contains(ats.ListItems[i].Diag_CMD) || !received.Contains(ats.ListItems[i].Diag_CMD1))
                {
                    AddLog("Check PHY Status FAIL !!!");
                    return false;
                }

                AddLog("Check PHY Status PASS .");
                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool Check_Secureboot(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string spec = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim().ToLower();
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = telnet.getMiddleString(received, cmd, prompt).Trim().ToLower();
                if (ats.ListItems[i].TestValue.Equals(spec))
                {
                    AddLog("Secureboot Unsupport !!!");
                    return false;
                }

                AddLog(ats.ListItems[i].ItemName + " PASS.");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckMMCModel(int i)
        {
            try
            {
                string cmd = ats.ListItems[i].Command;
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(cmd, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + cmd + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = received.Trim().Substring(received.IndexOf("]") + 1).Trim().Split(' ')[2];

                string[] limits = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim().Split('|');
                AddLog("[SPEC] " + ats.limits.limits[ats.ListItems[i].ItemName].lower_limit);
                foreach (string limit in limits)
                {
                    if (limit.Equals(ats.ListItems[i].TestValue))
                    {
                        AddLog("Check MMC Model PASS.");
                        return true;
                    }
                }

                AddLog("Check MMC Model FAIL !!!");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool TPG_CheckSum(int i)
        {
            ats.ListItems[i].TestValue = ats.ListItems[i].Command;
            AddLog("TPG Checksum: " + ats.ListItems[i].Command);
            return true;
        }

        public bool BZT_BootLoader(int i)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }

                if (!received.Contains(ats.ListItems[i].Diag_CMD))
                {
                    AddLog("Check BLE Version FAIL !!!");
                    return false;
                }

                ats.ListItems[i].TestValue = telnet.getMiddleString(received, ats.ListItems[i].Diag_CMD, ats.ListItems[i].Diag_CMD1).Trim();

                AddLog("Get Value = " + ats.ListItems[i].TestValue);
                AddLog("Spec = " + ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim());
                if (ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim().Equals(ats.ListItems[i].TestValue))
                {
                    AddLog("Check BLE version PASS.");
                    return true;
                }

                AddLog("Check BLE version FAIL !!!");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckQSDKVersion(int i)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }


                ats.ListItems[i].TestValue = telnet.getMiddleString(received.Trim(), ats.ListItems[i].Command, prompt).Trim();

                if (ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim().Equals(ats.ListItems[i].TestValue))
                {
                    AddLog("Check QSDK version PASS.");
                    return true;
                }

                AddLog("Check QSDK version FAIL !!!");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool WriteInfor(int i, int retry)
        {
            try
            {
                if (ats.testmode == TestMode.Debug)
                {
                    AddLog("Debug Mode, Skip this test .");
                    return true;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                string arguments = "";
                switch (ats.ListItems[i].Diag_CMD)
                {
                    case "SN":
                        arguments = ats.testDUT.mlbsn;
                        break;
                    case "MAC":
                        arguments = ChangeMACformat(ats.testDUT.ethernetmac).ToLower();
                        break;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Command + arguments, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = arguments;
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool MMCReadWriteSpeedTest(int i, int retry)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                string[] api_names = ats.ListItems[i].API_NAME.Trim().Split(',');
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }

                StringReader reader = new StringReader(received);
                double write_speed = -1;
                double read_speed = -1;
                int mode = 0;
                string line = "";
                while ((line = reader.ReadLine()) != null)
                {
                    if (line.Contains("Writing") && line.Contains(ats.ListItems[i].Diag_CMD))
                    {
                        string s = "";
                        while ((s = reader.ReadLine()) != null)
                        {
                            if (s.Contains("Reading"))
                            {
                                mode = 1;
                                continue;
                            }
                            if (s.Contains("seconds") && s.Contains("MB/s"))
                            {
                                if (mode == 0)
                                {
                                    write_speed = double.Parse(telnet.getMiddleString(s, "seconds,", "MB/s").Trim(), CultureInfo.InvariantCulture);
                                }
                                else if (mode == 1)
                                {
                                    read_speed = double.Parse(telnet.getMiddleString(s, "seconds,", "MB/s").Trim(), CultureInfo.InvariantCulture);
                                    break;
                                }
                            }
                        }
                        if (write_speed != -1 && read_speed != -1)
                        {
                            break;
                        }
                    }
                }

                AddLog("Read value : " + read_speed);
                AddLog("Write value : " + write_speed);
                double read_spec = double.Parse(ats.limits.limits[api_names[0]].lower_limit, CultureInfo.InvariantCulture);
                double write_spec = double.Parse(ats.limits.limits[api_names[1]].lower_limit, CultureInfo.InvariantCulture);
                AddLog("[SPEC] " + api_names[0] + " : ( " + read_spec + ", )");
                AddLog("[SPEC] " + api_names[1] + " : ( " + write_spec + ", )");

                if (read_speed < read_spec)
                {
                    AddLog("MMC Read speed FAIL !!!");
                    ats.AddToEeroAPI(api_names[0], false, read_speed.ToString(), i, true);
                    return false;
                }
                ats.AddToEeroAPI(api_names[0], true, read_speed.ToString(), i, true);

                if (write_speed < write_spec)
                {
                    AddLog("MMC Write speed FAIL !!!");
                    ats.AddToEeroAPI(api_names[1], false, write_speed.ToString(), i);
                    return false;
                }
                ats.AddToEeroAPI(api_names[1], true, write_speed.ToString(), i);

                AddLog("Check MMC Read/Write Speed PASS.");

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool USB_Detect(int i, int retry)
        {
            string received = "";
            string error = "";
            try
            {
                string prompt = ats.ListItems[i].Spec;
                ats.ListItems[i].TestValue = "FAIL";

                #region Open FIX COM
                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");
                #endregion

                #region Login telnet
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }
                #endregion

                #region power on usb
                if (!string.IsNullOrEmpty(ats.ListItems[i].CUT0))
                {
                    if (!fix.SendAndCheck_fix(ats.ListItems[i].CUT0, "OK", ref received, ref error, 1))
                    {
                        AddLog("Send " + ats.ListItems[i].CUT0 + " FAIL !");
                        return false;
                    }
                    Thread.Sleep(ats.ListItems[i].Time_Out1 * 1000);
                }
                #endregion

                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT1))
                    {
                        if (!fix.SendAndCheck_fix(ats.ListItems[i].CUT1, "OK", ref received, ref error, 1))
                        {
                            AddLog("Send " + ats.ListItems[i].CUT1 + " FAIL !");
                        }
                    }
                    return false;
                }

                if (received.Contains("No such file or directory"))
                {
                    AddLog(ats.ListItems[i].ItemName + " FAIL !!");
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT1))
                    {
                        if (!fix.SendAndCheck_fix(ats.ListItems[i].CUT1, "OK", ref received, ref error, 1))
                        {
                            AddLog("Send " + ats.ListItems[i].CUT1 + " FAIL !");
                        }
                    }
                    return false;
                }

                if (!received.Contains(ats.ListItems[i].Diag_CMD))
                {
                    AddLog(ats.ListItems[i].ItemName + " FAIL !!");
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT1))
                    {
                        if (!fix.SendAndCheck_fix(ats.ListItems[i].CUT1, "OK", ref received, ref error, 1))
                        {
                            AddLog("Send " + ats.ListItems[i].CUT1 + " FAIL !");
                        }
                    }
                    return false;
                }
                AddLog(ats.ListItems[i].ItemName + " PASS.");
                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //try
                //{
                //    #region power off usb
                //    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT1))
                //    {
                //        if (!fix.SendAndCheck_fix(ats.ListItems[i].CUT1, "OK", ref received, ref error, 1))
                //        {
                //            AddLog("Send " + ats.ListItems[i].CUT1 + " FAIL !");
                //        }
                //    }
                //    #endregion
                //}
                //catch { }

                telnet.LogoutTelnet();
                fix.Close();
            }

            return false;
        }
        public bool USBReadWriteTest(int i, int retry)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                string[] api_names = ats.ListItems[i].API_NAME.Trim().Split(',');
                ats.ListItems[i].TestValue = "-1";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }

                double write_speed = -1;
                double read_speed = -1;

                StringReader reader = new StringReader(received);
                string line = "";
                while ((line = reader.ReadLine()) != null)
                {
                    if (line.Contains("Writing"))
                    {
                        string s = "";
                        while ((s = reader.ReadLine()) != null)
                        {
                            if (s.Contains("seconds,") && s.Contains("MB/s"))
                            {
                                write_speed = double.Parse(telnet.getMiddleString(s, "seconds,", "MB/s").Trim(), CultureInfo.InvariantCulture);
                                break;
                            }
                        }
                    }

                    if (line.Contains("Reading"))
                    {
                        string s = "";
                        while ((s = reader.ReadLine()) != null)
                        {
                            if (s.Contains("seconds,") && s.Contains("MB/s"))
                            {
                                read_speed = double.Parse(telnet.getMiddleString(s, "seconds,", "MB/s").Trim());
                                break;
                            }
                        }
                    }
                }

                AddLog("Write value : " + write_speed);
                AddLog("Read value : " + read_speed);
                double write_spec = double.Parse(ats.limits.limits[api_names[0]].lower_limit, CultureInfo.InvariantCulture);
                double read_spec = double.Parse(ats.limits.limits[api_names[1]].lower_limit, CultureInfo.InvariantCulture);
                AddLog("[SPEC] " + api_names[0] + " : " + write_spec);
                AddLog("[SPEC] " + api_names[1] + " : " + read_spec);


                if (write_speed < write_spec)
                {
                    AddLog("USB Write speed FAIL !!!");
                    ats.AddToEeroAPI(api_names[0], false, write_speed.ToString(), i, true);
                    return false;
                }
                ats.AddToEeroAPI(api_names[0], true, write_speed.ToString(), i, true);

                if (read_speed < read_spec)
                {
                    AddLog("USB Read speed FAIL !!!");
                    ats.AddToEeroAPI(api_names[1], false, read_speed.ToString(), i);
                    return false;
                }
                ats.AddToEeroAPI(api_names[1], true, read_speed.ToString(), i);

                AddLog("Check USB Read/Write Speed PASS.");

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool ResetButtonTest(int i, int retry)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                string error = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");

                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                AddLog("Waiting....");
                bool rs = false;
                Thread t = new Thread(() =>
                {
                    rs = telnet.ReceiveDataFromTelnet(ats.ListItems[i].Time_Out, ats.ListItems[i].Diag_CMD, ref received);
                });
                t.IsBackground = true;
                t.Start();


                if (!fix.Send(ats.ListItems[i].Command, ref error))
                {
                    AddLog("Send command fail !!!");
                    return false;
                }

                t.Join();

                AddLog(received, LogType.DUT);
                fix.Send(ats.ListItems[i].Command1, ref error);

                if (rs)
                {
                    ats.ListItems[i].TestValue = "PASS";
                }

                return rs;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
                fix.Close();
            }

            return false;
        }

        public bool ResetButtonTest_manual(int i, int retry)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                string error = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                bool rs = false;
                Thread t = new Thread(() =>
                {
                    rs = telnet.ReceiveDataFromTelnet(ats.ListItems[i].Time_Out, ats.ListItems[i].Diag_CMD, ref received);
                    IntPtr windowPtr = FindWindowByCaption(IntPtr.Zero, "ResetButton");
                    if (windowPtr != IntPtr.Zero)
                    {
                        SendMessage(windowPtr, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                    }
                });
                t.IsBackground = true;
                t.Start();
                AddLog("Waiting OP press reset button....");
                MessageBox.Show("Ấn nút reset...\r\nPress reset button...", "ResetButton");

                t.Join();

                AddLog(received, LogType.DUT);

                if (rs)
                {
                    ats.ListItems[i].TestValue = "PASS";
                }

                return rs;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool EthernetSpeedTest_tx(int i, int retry)
        {
            try
            {
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;
                string received = "";
                ats.ListItems[i].TestValue = "-1";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                bool ping_rs = false;
                for (int j = 0; j <= 5; j++)
                {
                    if (!telnet.SendAndCheck(ats.ListItems[i].Command, spec, ref received, timeout))
                    {
                        AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                        return false;
                    }
                    if (received.Contains("ttl=") && received.Contains("time="))
                    {
                        ping_rs = true;
                        break;
                    }
                }

                if (!ping_rs)
                {
                    return false;
                }

                dos.ExecuteDOSCommand(ats.current_directory + @"\userspace_speedtest\userspace_speedtest.exe", ats.ListItems[i].Diag_CMD);

                Thread.Sleep(1000);

                telnet.SendCommandToTelnet(ats.ListItems[i].Diag_CMD1);
                Thread.Sleep(ats.ListItems[i].Time_Out1 * 1000);

                telnet.SendCommandToTelnet("\x3");

                telnet.ReceiveDataFromTelnet(timeout, spec, ref received);

                dos.ReceiveDOSMessage(ref received);
                dos.TerminateProcess();

                string svalue = received.Substring(received.IndexOf(ats.ListItems[i].Diag_CMD2) + ats.ListItems[i].Diag_CMD2.Length);
                double dvalue = double.Parse(svalue.Trim(), CultureInfo.InvariantCulture);
                int value = Convert.ToInt32(dvalue / 1024 / 1024);
                ats.ListItems[i].TestValue = value.ToString();
                AddLog("Speed value = " + value);
                double limit = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit, CultureInfo.InvariantCulture);
                AddLog("[SPEC] ( " + limit + ", )");
                if (value < limit)
                {
                    return false;
                }

                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool EthernetSpeedTest_rx(int i, int retry)
        {
            try
            {
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;
                string received = "";
                ats.ListItems[i].TestValue = "-1";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                telnet.SendCommandToTelnet(ats.ListItems[i].Diag_CMD1);

                Thread.Sleep(1000);

                dos.ExecuteDOSCommand(ats.current_directory + @"\userspace_speedtest\userspace_speedtest.exe", ats.ListItems[i].Diag_CMD);

                Thread.Sleep(ats.ListItems[i].Time_Out * 1000);

                telnet.SendCommandToTelnet("\x3");

                telnet.ReceiveDataFromTelnet(timeout, spec, ref received);

                string s = "";
                //dos.ReceiveDOSMessage(ref s);
                dos.TerminateProcess();

                string svalue = telnet.getMiddleString(received.Trim(), ats.ListItems[i].Diag_CMD2, spec).Trim();

                double dvalue = double.Parse(svalue.Trim(), CultureInfo.InvariantCulture);
                int value = Convert.ToInt32(dvalue / 1024 / 1024);
                ats.ListItems[i].TestValue = value.ToString();
                AddLog("Speed value = " + value);
                double limit = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit, CultureInfo.InvariantCulture);
                AddLog("[SPEC] ( " + limit + ", )");
                if (value < limit)
                {
                    return false;
                }

                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool ThroughPut_Test(int i, int retry)
        {
            try
            {
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;
                string[] api_names = ats.ListItems[i].API_NAME.Trim().Split(',');
                string received = "";
                ats.ListItems[i].TestValue = "-1";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                #region DUT ping golden
                bool ping_rs = false;
                for (int j = 0; j <= 5; j++)
                {
                    if (!telnet.SendAndCheck(ats.ListItems[i].Command, spec, ref received, timeout))
                    {
                        AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                        return false;
                    }
                    if (received.Contains("ttl=") && received.Contains("time="))
                    {
                        ping_rs = true;
                        break;
                    }
                }

                if (!ping_rs)
                {
                    return false;
                }
                #endregion

                if (ats.Iperf_sv_flag == 1)
                {
                    try
                    {
                        AddLog("********** Connect Iperf server Tool **********");
                        ats.cl.Connect(ats.Iperf_IP.Trim(), 9999);
                        Thread.Sleep(1000);
                        ats.cl.WriteLineAndGetReply("iperf_run", TimeSpan.FromSeconds(5));
                        if (ats.iperf_datare.Contains("OK"))
                        {
                            AddLog("Close -> Open iperf server done.");
                        }
                        else
                        {
                            AddLog("Close -> Open iperf server error.");
                        }
                        ats.cl.Disconnect();
                    }
                    catch (Exception ex)
                    {
                        AddLog("Iperf server error : " + ex.Message);
                    }
                }

                AddLog("iperf3.exe " + ats.ListItems[i].Diag_CMD);

                if (!dos.ExecuteDOSCommand(ats.current_directory + @"\iperf3\iperf3.exe", ats.ListItems[i].Diag_CMD, true, ref received, ats.ListItems[i].Time_Out1 * 1000, false))
                {
                    AddLog("Execute Iperf FAIL !!!");
                    return false;
                }

                AddLog(received);

                dos.TerminateProcess();

                string[] lines = received.Split('\n');
                for (int j = lines.Length - 1; j >= 0; j--)
                {
                    string line = lines[j].Trim();
                    if (line.StartsWith("[SUM]") && line.Contains("receiver") && line.Contains(ats.ListItems[i].CUT1))
                    {
                        string svalue = telnet.getMiddleString(line, ats.ListItems[i].CUT0, ats.ListItems[i].CUT1).Trim();
                        double dvalue = double.Parse(svalue.Trim(), CultureInfo.InvariantCulture);
                        //if (ats.ListItems[i].CUT1 == "Gbits/sec")
                        //{
                        //    dvalue = dvalue * 1000;
                        //}
                        ats.ListItems[i].TestValue = dvalue.ToString();
                        AddLog("Speed value = " + dvalue);
                        double limit = double.Parse(ats.limits.limits[api_names[0]].lower_limit, CultureInfo.InvariantCulture);
                        AddLog("[SPEC] ( " + limit + ", )");
                        if (dvalue >= limit)
                        {
                            AddLog(ats.ListItems[i].ItemName + " PASS.");
                            ats.AddToEeroAPI(api_names[0], true, dvalue.ToString(), i, true);
                            ats.AddToEeroAPI(api_names[1], true, dvalue.ToString(), i);
                            return true;
                        }
                        else
                        {
                            AddLog(ats.ListItems[i].ItemName + " FAIL !!!");
                            ats.AddToEeroAPI(api_names[0], false, dvalue.ToString(), i, true);
                            ats.AddToEeroAPI(api_names[1], false, dvalue.ToString(), i);
                            return false;
                        }
                    }
                }

                AddLog(ats.ListItems[i].ItemName + " FAIL !!!");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
                dos.TerminateProcess();
                dos.KillTaskProcess("iperf3");
            }

            return false;
        }
        public bool ThroughPut_Test_RTT(int i, int retry)
        {
            try
            {
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;
                string received = "";
                ats.ListItems[i].TestValue = "-1";
                //if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                //{
                //    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                //    return false;
                //}

                #region DUT ping golden PC
                bool ping_rs = false;
                int icount = 0;
                ping_received = "";
                int k = 30;

                ProcessStartInfo psi = new ProcessStartInfo("arp", "-d")
                {
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                while (k > 0)
                {
                    k--;

                    if (k == 10 || k == 20)
                    {
                        AddLog("Send : arp -d");

                        // Tạo một đối tượng Process và thực hiện lệnh
                        using (Process process = new Process { StartInfo = psi })
                        {
                            process.Start();
                            process.WaitForExit();
                        }
                    }

                    if (!dos.PingA(ats.ListItems[i].Command, 1, ref ping_received))
                    {
                        AddLog("Request timed out.", LogType.PC);
                    }
                    else
                    {
                        AddLog(ping_received, LogType.PC);
                        icount++;
                    }
                    if (icount == 1)
                    {
                        ping_rs = true;
                        break;
                    }
                    Thread.Sleep(1000);
                }

                if (!ping_rs)
                {
                    return false;
                }
                #endregion

                if (ats.Iperf_sv_flag == 1)
                {
                    try
                    {
                        AddLog("********** Connect Iperf server Tool **********");
                        ats.cl.Connect(ats.Iperf_IP.Trim(), 9999);
                        ats.cl.WriteLineAndGetReply("iperf_run", TimeSpan.FromSeconds(3));
                        if (ats.iperf_datare.Contains("OK"))
                        {
                            AddLog("Close -> Open iperf server done.");
                        }
                        else
                        {
                            AddLog("Close -> Open iperf server error.");
                        }
                        ats.cl.Disconnect();
                    }
                    catch (Exception ex)
                    {
                        AddLog("Iperf server error : " + ex.Message);
                    }
                }

                AddLog("iperf3.exe " + ats.ListItems[i].Diag_CMD);

                if (!dos.ExecuteDOSCommand(ats.current_directory + @"\iperf3\iperf3.exe", ats.ListItems[i].Diag_CMD, true, ref received, ats.ListItems[i].Time_Out1 * 1000, false))
                {
                    AddLog("Execute Iperf FAIL !!!");
                    return false;
                }

                AddLog(received);

                dos.TerminateProcess();

                string[] lines = received.Split('\n');
                for (int j = lines.Length - 1; j >= 0; j--)
                {
                    string line = lines[j].Trim();
                    if (line.StartsWith("[SUM]") && line.Contains("receiver") && line.Contains(ats.ListItems[i].CUT1))
                    {
                        string svalue = telnet.getMiddleString(line, ats.ListItems[i].CUT0, ats.ListItems[i].CUT1).Trim();
                        double dvalue = double.Parse(svalue.Trim(), CultureInfo.InvariantCulture);
                        if (ats.ListItems[i].CUT1 == "Gbits/sec")
                        {
                            dvalue = dvalue * 1000;
                        }
                        ats.ListItems[i].TestValue = dvalue.ToString();
                        AddLog("Speed value = " + dvalue);
                        double limit = double.Parse(ats.limits.limits[ats.ListItems[i].ItemName].lower_limit, CultureInfo.InvariantCulture);
                        AddLog("[SPEC] ( " + limit + ", )");
                        if (dvalue >= limit)
                        {
                            AddLog(ats.ListItems[i].ItemName + " PASS.");
                            return true;
                        }
                        else
                        {
                            AddLog(ats.ListItems[i].ItemName + " FAIL !!!");
                            return false;
                        }
                    }
                }

                AddLog(ats.ListItems[i].ItemName + " FAIL !!!");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
                dos.TerminateProcess();
                dos.KillTaskProcess("iperf3");
            }

            return false;
        }

        private bool Run_TP_CMD(string folder, string cmd)
        {
            try
            {
                string command = cmd;
                string workingDirectory = folder;

                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = "cmd.exe",
                    Arguments = $"/c {command}",
                    WorkingDirectory = workingDirectory,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                Process process = new Process { StartInfo = psi };
                process.Start();

                process.WaitForExit();
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }
        public bool ThroughPut_Test_RTT_Multi(int i, int retry)
        {
            try
            {
                string spec = ats.ListItems[i].Spec;
                int timeout = ats.ListItems[i].Time_Out;
                string received = "";
                string received2 = "";

                ats.ListItems[i].TestValue = "-1";
                string[] api_names = ats.ListItems[i].API_NAME.Trim().Split(',');

                #region DUT ping golden PC
                bool ping_rs = false;
                bool ping_rs2 = false;

                bool TP_run = false;
                bool TP_run2 = false;
                //int icount = 0;
                ping_received = "";
                ping_received2 = "";
                int k = 30;

                ProcessStartInfo psi = new ProcessStartInfo("arp", "-d")
                {
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                AddLog("Ping to " + ats.ListItems[i].Command);
                while (k > 0)
                {
                    k--;

                    if (k == 10 || k == 20)
                    {
                        AddLog("Send : arp -d");

                        // Tạo một đối tượng Process và thực hiện lệnh
                        using (Process process = new Process { StartInfo = psi })
                        {
                            process.Start();
                            process.WaitForExit();
                        }
                    }

                    if (!dos.PingA(ats.ListItems[i].Command, 1, ref ping_received))
                    {
                        AddLog(ping_received, LogType.PC);
                    }
                    else
                    {
                        AddLog(ping_received, LogType.PC);
                        ping_rs = true;
                        break;
                    }
                    Thread.Sleep(1000);
                }

                AddLog("Ping to " + ats.ListItems[i].Command1);
                k = 30;
                while (k > 0)
                {
                    k--;

                    if (k == 10 || k == 20)
                    {
                        AddLog("Send : arp -d");

                        using (Process process = new Process { StartInfo = psi })
                        {
                            process.Start();
                            process.WaitForExit();
                        }
                    }

                    if (!dos.PingA(ats.ListItems[i].Command1, 1, ref ping_received2))
                    {
                        AddLog(ping_received2, LogType.PC);
                    }
                    else
                    {
                        AddLog(ping_received2, LogType.PC);
                        ping_rs2 = true;
                        break;
                    }
                    Thread.Sleep(1000);
                }

                if (!ping_rs || !ping_rs2)
                {
                    return false;
                }
                #endregion

                if (ats.Iperf_sv_flag == 1)
                {
                    try
                    {
                        AddLog("********** Connect Iperf server Tool **********");
                        ats.cl.Connect(ats.Iperf_IP.Trim(), 9999);
                        ats.cl.WriteLineAndGetReply("iperf_run", TimeSpan.FromSeconds(3));
                        if (ats.iperf_datare.Contains("OK"))
                        {
                            AddLog("Close -> Open iperf server done.");
                        }
                        else
                        {
                            AddLog("Close -> Open iperf server error.");
                        }
                        ats.cl.Disconnect();
                    }
                    catch (Exception ex)
                    {
                        AddLog("Iperf server error : " + ex.Message);
                    }
                }

                Thread test2G = new Thread(() =>
                {
                    AddLog(ats.ListItems[i].Diag_CMD);

                    if (!Run_TP_CMD(ats.current_directory + @"\iperf3", ats.ListItems[i].Diag_CMD))
                    {
                        AddLog("Execute Iperf FAIL !!!");
                    }
                    else
                    {
                        TP_run = true;
                    }    
                });
                test2G.Start();

                Thread test5G = new Thread(() =>
                {
                    AddLog(ats.ListItems[i].Diag_CMD1);

                    if (!Run_TP_CMD(ats.current_directory + @"\iperf3", ats.ListItems[i].Diag_CMD1))
                    {
                        AddLog("Execute Iperf FAIL !!!");
                    }
                    else
                    {
                        TP_run2 = true;
                    }
                });
                test5G.Start();

                test2G.Join();
                test5G.Join();
                dos.TerminateProcess();

                if (!TP_run || !TP_run2)
                {
                    AddLog("Run Iperf fail.");
                    return false;
                }

                AddLog("Check 2G Result:");
                string result_2G = File.ReadAllText(ats.current_directory + @"\iperf3\2G_log.txt");
                AddLog(result_2G);

                string[] lines = result_2G.Split('\n');
                for (int j = lines.Length - 1; j >= 0; j--)
                {
                    string line = lines[j].Trim();
                    if (line.StartsWith("[SUM]") && line.Contains("receiver") && line.Contains(ats.ListItems[i].CUT1))
                    {
                        string svalue = telnet.getMiddleString(line, ats.ListItems[i].CUT0, ats.ListItems[i].CUT1).Trim();
                        double dvalue = double.Parse(svalue.Trim(), CultureInfo.InvariantCulture);
                        if (ats.ListItems[i].CUT1 == "Gbits/sec")
                        {
                            dvalue = dvalue * 1000;
                        }
                        ats.ListItems[i].TestValue = dvalue.ToString();
                        AddLog("Speed value = " + dvalue);
                        double limit = double.Parse(ats.limits.limits[api_names[0]].lower_limit, CultureInfo.InvariantCulture);
                        AddLog("[SPEC] ( " + limit + ", )");
                        if (dvalue >= limit)
                        {
                            AddLog(api_names[0] + " PASS.");
                            ats.AddToEeroAPI(api_names[0], true, dvalue.ToString(), i);
                        }
                        else
                        {
                            AddLog(api_names[0] + " FAIL.");
                            ats.AddToEeroAPI(api_names[0], false, dvalue.ToString(), i);
                            return false;
                        }
                    }
                }

                AddLog("Check 5G Result:");
                string result_5G = File.ReadAllText(ats.current_directory + @"\iperf3\5G_log.txt");
                AddLog(result_5G);

                dos.TerminateProcess();

                string[] lines2 = result_5G.Split('\n');
                for (int j = lines2.Length - 1; j >= 0; j--)
                {
                    string line = lines2[j].Trim();
                    if (line.StartsWith("[SUM]") && line.Contains("receiver") && line.Contains(ats.ListItems[i].CUT1))
                    {
                        double dvalue = 0;
                        if (line.Contains(ats.ListItems[i].CUT0))
                        {
                            string svalue = telnet.getMiddleString(line, ats.ListItems[i].CUT0, ats.ListItems[i].CUT1).Trim();
                            dvalue = double.Parse(svalue.Trim(), CultureInfo.InvariantCulture);
                        }
                        if (line.Contains("GBytes"))
                        {
                            string svalue = telnet.getMiddleString(line, "GBytes", ats.ListItems[i].CUT1).Trim();
                            dvalue = double.Parse(svalue.Trim(), CultureInfo.InvariantCulture);
                        }
                        
                        if (ats.ListItems[i].CUT1 == "Gbits/sec")
                        {
                            dvalue = dvalue * 1000;
                        }
                        ats.ListItems[i].TestValue = dvalue.ToString();
                        AddLog("Speed value = " + dvalue);
                        double limit = double.Parse(ats.limits.limits[api_names[1]].lower_limit, CultureInfo.InvariantCulture);
                        AddLog("[SPEC] ( " + limit + ", )");
                        if (dvalue >= limit)
                        {
                            AddLog(api_names[1] + " PASS.");
                            ats.AddToEeroAPI(api_names[1], true, dvalue.ToString(), i, true);
                        }
                        else
                        {
                            AddLog(api_names[1] + " FAIL.");
                            if (api_names[1].Contains("_tx"))
                            {
                                ats.error_code = "PARALLEL.5G.TX.L";
                                ats.error_description = "wifi_speed_parallel_5570_tx_tooLow";
                            }
                            if (api_names[1].Contains("_rx"))
                            {
                                ats.error_code = "PARALLEL.5G.RX.L";
                                ats.error_description = "wifi_speed_parallel_5570_rx_tooLow";
                            }

                            ats.AddToEeroAPI(api_names[1], false, dvalue.ToString(), i, true);
                            return false;
                        }
                    }
                }

                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
                dos.TerminateProcess();
                dos.KillTaskProcess("iperf3");
            }

            return false;
        }
        public bool WifiStart(int i, int retry)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string FileCMD = ats.ListItems[i].Command;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!File.Exists(FileCMD))
                {
                    AddLog(FileCMD + " not exists !!!");
                    return false;
                }

                string[] cmd = File.ReadAllLines(FileCMD);
                foreach (string line in cmd)
                {
                    AddLog("Send : " + line);
                    if (!telnet.SendAndCheck(line, prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + line + " FAIL !");
                        return false;
                    }
                }


                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CheckDUTInfo(int i, int retry)
        {
            try
            {
                if (ats.testmode == TestMode.Debug)
                {
                    AddLog("Debug Mode, Skip this test .");
                    ats.ListItems[i].TestValue = "";
                    return true;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }
                

                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }
                string value = "";
                string spec = "";

                switch (ats.ListItems[i].Diag_CMD)
                {
                    case "SN":
                        value = telnet.getMiddleString(received, "serial=", prompt).Trim();
                        spec = ats.testDUT.mlbsn;
                        break;
                    case "MAC":
                        //value = telnet.getMiddleString(received, "mac=", prompt).Trim().Replace(":", "").ToUpper();
                        //spec = ats.testDUT.ethernetmac;
                        value = telnet.getMiddleString(received, "mac=", prompt).Trim();
                        spec = ChangeMACformat(ats.testDUT.ethernetmac).ToLower();
                        break;
                }

                ats.ListItems[i].TestValue = value;
                AddLog("Get Value : " + value);
                AddLog("Spec : " + spec);

                if (value != spec)
                {
                    AddLog("Check " + ats.ListItems[i].Diag_CMD + " FAIL !!!");
                    return false;
                }
                AddLog("Check " + ats.ListItems[i].Diag_CMD + " PASS.");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }
        public bool Set_DUT_IP(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            try
            {
                if (ats.testmode == TestMode.Debug)
                {
                    AddLog("Debug Mode, Skip this test .");
                    ats.ListItems[i].TestValue = "PASS";
                    return true;
                }
                if (string.IsNullOrEmpty(ats.testDUT.IP))
                {
                    AddLog("Haven't IP");
                    return false;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                Ping pingSender = new Ping();

                if (retry > 0)
                {
                    AddLog("Ping to 192.168.1.1");
                    AddLog("Ping to " + ats.testDUT.IP);
                    int time = 30; // Số lần thử ping
                    for (int p = 0; p < time; p++)
                    {
                        try
                        {
                            PingReply reply = pingSender.Send(ats.testDUT.IP);
                            if (reply.Status == IPStatus.Success)
                            {
                                AddLog($"Reply from {reply.Address}: bytes={reply.Buffer.Length} time={reply.RoundtripTime}ms TTL={reply.Options.Ttl}");

                                if (!telnet.LoginTelnet(ats.testDUT.IP, "23", "", "", ats.ListItems[i].Spec))
                                {
                                    if (!telnet.LoginTelnet(ats.testDUT.IP, "23", "", "", "#"))
                                    {
                                        AddLog("Telnet to " + ats.testDUT.IP + " FAIL !!!");
                                        return false;
                                    }
                                }

                                if (!telnet.SendAndCheck("uci set network.lan.ipaddr=" + ats.testDUT.IP, prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                if (!telnet.SendAndCheck("uci set network.lan.netmask=255.0.0.0", prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                if (!telnet.SendAndCheck("uci commit", prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                Thread.Sleep(2000);
                                if (!telnet.SendAndCheck("sync;sync;sync", prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                AddLog("Sleep 3s");
                                Thread.Sleep(3000);
                                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received, 2))
                                {
                                }
                                Thread.Sleep(2000);

                                AddLog($"Pinging {ats.testDUT.IP} with 32 bytes of data:");
                                //Ping to new IP

                                int successCount1 = 0;
                                int attempts1 = 30; // Số lần thử ping
                                for (int t = 0; t < attempts1; t++)
                                {
                                    try
                                    {
                                        PingReply reply1 = pingSender.Send(ats.testDUT.IP);
                                        if (reply1.Status == IPStatus.Success)
                                        {
                                            successCount1++;
                                            AddLog($"Reply from {reply1.Address}: bytes={reply1.Buffer.Length} time={reply1.RoundtripTime}ms TTL={reply1.Options.Ttl}");
                                        }
                                        else
                                        {
                                            AddLog("Request timed out.");
                                        }

                                        // Nếu đạt 5 lần ping thành công, hiển thị thông báo và thoát khỏi vòng lặp
                                        if (successCount1 >= 3)
                                        {
                                            //AddLog("Ping success 5 times.");
                                            break;
                                        }
                                    }
                                    catch (Exception e)
                                    {
                                        AddLog($"Exception: {e.Message}");
                                    }

                                    // Đợi 1 giây trước khi thử ping lần tiếp theo
                                    Thread.Sleep(1000);
                                }

                                // Nếu không đạt được 5 lần ping thành công, hiển thị thông báo
                                if (successCount1 < 3)
                                {
                                    AddLog("Ping to new IP fail");
                                    ats.ListItems[i].TestValue = ats.testDUT.IP;
                                    return false;
                                }

                                ats.ListItems[i].TestValue = ats.testDUT.IP;
                                return true;
                            }
                            else
                            {
                                AddLog("Request timed out.");
                            }

                            PingReply reply2 = pingSender.Send(ats.ListItems[i].DUT_IP);
                            if (reply2.Status == IPStatus.Success)
                            {
                                AddLog($"Reply from {reply2.Address}: bytes={reply2.Buffer.Length} time={reply2.RoundtripTime}ms TTL={reply2.Options.Ttl}");

                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                                {
                                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                    {
                                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                        return false;
                                    }
                                }

                                if (!telnet.SendAndCheck("uci set network.lan.ipaddr=" + ats.testDUT.IP, prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                if (!telnet.SendAndCheck("uci set network.lan.netmask=255.0.0.0", prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                if (!telnet.SendAndCheck("uci commit", prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                Thread.Sleep(2000);
                                if (!telnet.SendAndCheck("sync;sync;sync", prompt, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send command FAIL !");
                                    return false;
                                }
                                AddLog("Sleep 3s");
                                Thread.Sleep(3000);
                                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received, 2))
                                {
                                }
                                Thread.Sleep(2000);

                                AddLog($"Pinging {ats.testDUT.IP} with 32 bytes of data:");
                                //Ping to new IP

                                int successCount1 = 0;
                                int attempts1 = 30; // Số lần thử ping
                                for (int t = 0; t < attempts1; t++)
                                {
                                    try
                                    {
                                        PingReply reply3 = pingSender.Send(ats.testDUT.IP);
                                        if (reply3.Status == IPStatus.Success)
                                        {
                                            successCount1++;
                                            AddLog($"Reply from {reply3.Address}: bytes={reply3.Buffer.Length} time={reply3.RoundtripTime}ms TTL={reply3.Options.Ttl}");
                                        }
                                        else
                                        {
                                            AddLog("Request timed out.");
                                        }

                                        // Nếu đạt 5 lần ping thành công, hiển thị thông báo và thoát khỏi vòng lặp
                                        if (successCount1 >= 3)
                                        {
                                            //AddLog("Ping success 5 times.");
                                            break;
                                        }
                                    }
                                    catch (Exception e)
                                    {
                                        AddLog($"Exception: {e.Message}");
                                    }

                                    // Đợi 1 giây trước khi thử ping lần tiếp theo
                                    Thread.Sleep(1000);
                                }

                                // Nếu không đạt được 5 lần ping thành công, hiển thị thông báo
                                if (successCount1 < 3)
                                {
                                    AddLog("Ping to new IP fail");
                                    ats.ListItems[i].TestValue = ats.testDUT.IP;
                                    return false;
                                }

                                ats.ListItems[i].TestValue = ats.testDUT.IP;
                                return true;
                            }
                            else
                            {
                                AddLog("Request timed out.");
                            }
                        }
                        catch (Exception e)
                        {
                            AddLog($"Exception: {e.Message}");
                        }

                        // Đợi 1 giây trước khi thử ping lần tiếp theo
                        Thread.Sleep(1000);
                    }
                }
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                if (!telnet.SendAndCheck("uci set network.lan.ipaddr=" + ats.testDUT.IP, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("uci set network.lan.netmask=255.0.0.0", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("uci commit", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                Thread.Sleep(2000);
                if (!telnet.SendAndCheck("sync;sync;sync", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                AddLog("Sleep 3s");
                Thread.Sleep(3000);
                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received, 2))
                {
                }
                Thread.Sleep(2000);

                AddLog($"Pinging {ats.testDUT.IP} with 32 bytes of data:");
                //Ping to new IP
                
                int successCount = 0;
                int attempts = 30; // Số lần thử ping
                for (int p = 0; p < attempts; p++)
                {
                    try
                    {
                        PingReply reply = pingSender.Send(ats.testDUT.IP);
                        if (reply.Status == IPStatus.Success)
                        {
                            successCount++;
                            AddLog($"Reply from {reply.Address}: bytes={reply.Buffer.Length} time={reply.RoundtripTime}ms TTL={reply.Options.Ttl}");
                        }
                        else
                        {
                            AddLog("Request timed out.");
                        }

                        // Nếu đạt 5 lần ping thành công, hiển thị thông báo và thoát khỏi vòng lặp
                        if (successCount >= 3)
                        {
                            //AddLog("Ping success 5 times.");
                            break;
                        }
                    }
                    catch (Exception e)
                    {
                        AddLog($"Exception: {e.Message}");
                    }

                    // Đợi 1 giây trước khi thử ping lần tiếp theo
                    Thread.Sleep(1000);
                }

                // Nếu không đạt được 5 lần ping thành công, hiển thị thông báo
                if (successCount < 3)
                {
                    AddLog("Ping to new IP fail");
                    ats.ListItems[i].TestValue = ats.testDUT.IP;
                    return false;
                }

                ats.ListItems[i].TestValue = ats.testDUT.IP;
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool Reset_DUT_IP(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            try
            {
                if (string.IsNullOrEmpty(ats.testDUT.IP))
                {
                    AddLog("Haven't IP");
                    return false;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.LoginTelnet(ats.testDUT.IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.testDUT.IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.testDUT.IP + " FAIL !!!");
                        return false;
                    }
                }

                if (!telnet.SendAndCheck("uci set network.lan.ipaddr=192.168.1.1", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("uci set network.lan.netmask=255.255.255.0", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("uci commit network", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                Thread.Sleep(2000);
                if (!telnet.SendAndCheck("sync", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received, 2))
                {
                }
                Thread.Sleep(2000);

                AddLog($"Pinging 192.168.1.1 with 32 bytes of data:");
                //Ping to new IP
                Ping pingSender = new Ping();
                int successCount = 0;
                int attempts = 20; // Số lần thử ping
                for (int p = 0; p < attempts; p++)
                {
                    try
                    {
                        PingReply reply = pingSender.Send("192.168.1.1");
                        if (reply.Status == IPStatus.Success)
                        {
                            successCount++;
                            AddLog($"Reply from {reply.Address}: bytes={reply.Buffer.Length} time={reply.RoundtripTime}ms TTL={reply.Options.Ttl}");
                        }
                        else
                        {
                            AddLog("Request timed out.");
                        }

                        // Nếu đạt 5 lần ping thành công, hiển thị thông báo và thoát khỏi vòng lặp
                        if (successCount >= 1)
                        {
                            //AddLog("Ping success 5 times.");
                            break;
                        }
                    }
                    catch (Exception e)
                    {
                        AddLog($"Exception: {e.Message}");
                    }

                    // Đợi 1 giây trước khi thử ping lần tiếp theo
                    Thread.Sleep(1000);
                }
                ats.ListItems[i].TestValue = "PASS";
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool Set_DUT_IP_ForRunin(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            try
            {
                if (string.IsNullOrEmpty(ats.testDUT.IP))
                {
                    AddLog("Haven't IP");
                    return false;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                if (!telnet.SendAndCheck("uci set network.lan.ipaddr=" + ats.testDUT.IP, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("uci set network.lan.netmask=255.0.0.0", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("uci commit network", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                Thread.Sleep(2000);
                if (!telnet.SendAndCheck("sync", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received, 2))
                {
                }
                Thread.Sleep(2000);

                AddLog($"Pinging {ats.testDUT.IP} with 32 bytes of data:");
                //Ping to new IP
                Ping pingSender = new Ping();
                int successCount = 0;
                int attempts = 20; // Số lần thử ping
                for (int p = 0; p < attempts; p++)
                {
                    try
                    {
                        PingReply reply = pingSender.Send(ats.testDUT.IP);
                        if (reply.Status == IPStatus.Success)
                        {
                            successCount++;
                            AddLog($"Reply from {reply.Address}: bytes={reply.Buffer.Length} time={reply.RoundtripTime}ms TTL={reply.Options.Ttl}");
                        }
                        else
                        {
                            AddLog("Request timed out.");
                        }

                        // Nếu đạt 5 lần ping thành công, hiển thị thông báo và thoát khỏi vòng lặp
                        if (successCount >= 1)
                        {
                            //AddLog("Ping success 5 times.");
                            break;
                        }
                    }
                    catch (Exception e)
                    {
                        AddLog($"Exception: {e.Message}");
                    }

                    // Đợi 1 giây trước khi thử ping lần tiếp theo
                    Thread.Sleep(1000);
                }

                // Nếu không đạt được 5 lần ping thành công, hiển thị thông báo
                if (successCount < 1)
                {
                    if (!telnet.LoginTelnet(ats.testDUT.IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.testDUT.IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.testDUT.IP + " FAIL !!!");
                            return false;
                        }
                    }

                    if (!telnet.SendAndCheck("uci set network.lan.ipaddr=192.168.1.1", prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send command FAIL !");
                        return false;
                    }
                    if (!telnet.SendAndCheck("uci set network.lan.netmask=255.255.255.0", prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send command FAIL !");
                        return false;
                    }
                    if (!telnet.SendAndCheck("uci commit network", prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send command FAIL !");
                        return false;
                    }
                    Thread.Sleep(2000);
                    if (!telnet.SendAndCheck("sync", prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send command FAIL !");
                        return false;
                    }
                    if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received, 2))
                    {
                    }
                    Thread.Sleep(2000);
                    AddLog("Failed to get 5 successful pings.");
                    ats.ListItems[i].TestValue = ats.testDUT.IP;
                    return false;
                }

                ats.ListItems[i].TestValue = ats.testDUT.IP;
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }
        public bool TrueItem(int i)
        {
            ats.ListItems[i].TestValue = "PASS";
            return true;
        }
        public bool ScanWIFI(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";

                // Địa chỉ MAC cần tìm
                string targetMacAddress = "9c:0b:05:b2:55:47";
                // Chạy lệnh netsh
                Process process = new Process();
                process.StartInfo.FileName = "netsh";
                process.StartInfo.Arguments = "wlan show networks mode=bssid";
                process.StartInfo.RedirectStandardOutput = true;
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.CreateNoWindow = true;
                process.Start();

                // Đọc kết quả
                string output = process.StandardOutput.ReadToEnd();
                process.WaitForExit();

                // Tìm kiếm địa chỉ MAC và SSID
                using (StringReader reader = new StringReader(output))
                {
                    string line;
                    string currentSSID = null;
                    while ((line = reader.ReadLine()) != null)
                    {
                        if (line.Trim().StartsWith("SSID "))
                        {
                            currentSSID = line.Split(':')[1].Trim();
                        }
                        if (line.Trim().StartsWith("BSSID "))
                        {
                            string macAddress = line.Split(':')[1].Trim();
                            if (macAddress.Equals(targetMacAddress, StringComparison.OrdinalIgnoreCase))
                            {
                                AddLog($"Found MAC {targetMacAddress} belonging to SSID: {currentSSID}");
                                ats.ListItems[i].TestValue = targetMacAddress;
                                return true;
                            }
                        }
                    }
                }
                AddLog($"MAC {targetMacAddress} not found.");
                return false;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }
        public bool CheckEMMC(int i, int retry)
        {
            try
            {
                if (ats.testmode == TestMode.Debug)
                {
                    AddLog("Debug Mode, Skip this test .");
                    ats.ListItems[i].TestValue = "";
                    return true;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }
                if (received.Contains(ats.ListItems[i].Diag_CMD))
                {
                    if (!telnet.SendAndCheck(ats.ListItems[i].Command1, prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                        return false;
                    }
                    if (!received.Contains(ats.ListItems[i].Diag_CMD1))
                    {
                        AddLog("EXT_CSD code incorrect.");
                        return false;
                    }
                }
                ats.ListItems[i].TestValue = "PASS";
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }

        public bool MBFT_GetSweepValue(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            bool func_result = true;
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();

            try
            {
                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    return false;
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }
                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;

                    if (key.Contains("SENS") && !key.Contains("JAM"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        if (frequency.Equals("5630"))
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-87" + "_a" + ant;
                            targetPower = -87;
                        }
                        else if (frequency.Equals("5530"))
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-84" + "_a" + ant;
                            targetPower = -84;
                        }
                        else if (frequency.Equals("5570"))
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-81" + "_a" + ant;
                            targetPower = -81;
                        }
                        else
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;
                        }    
                        
                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }    
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    if (key.Contains("5G JAM SENS"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        json_name = "5gjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    if (key.Contains("2G JAM SENS"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        if (frequency.Equals("5630"))
                        {
                            json_name = "2gjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-87" + "_a" + ant;
                            targetPower = -87;
                        }
                        else
                        {
                            json_name = "2gjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;
                        }

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    if (key.Contains("DDR JAMMING SENS"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        if (frequency.Equals("5530"))
                        {
                            json_name = "ddjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-84" + "_a" + ant;
                            targetPower = -84;
                        }
                        else if (frequency.Equals("5570"))
                        {
                            json_name = "ddjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-81" + "_a" + ant;
                            targetPower = -81;
                        }
                        else
                        {
                            json_name = "ddjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;
                        }

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                }
                if (func_result)
                {
                    ats.ListItems[i].TestValue = "PASS";
                    return true;
                }
                else
                {
                    ats.ListItems[i].TestValue = "FAIL";
                    return false;
                }
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }
        public bool Check_DHCP_MAC(int i, int retry)
        {
            try
            {
                if (ats.testmode == TestMode.Debug)
                {
                    AddLog(ats.ListItems[i].CUT1);
                    if (ats.ListItems[i].CUT1 != "1")
                    {
                        AddLog("Debug Mode, Skip this test .");
                        ats.ListItems[i].TestValue = "";
                        return true;
                    }
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                //string wan_mac = "";
                //string mac = ChangeMACformat(ats.testDUT.ethernetmac).ToLower();
                //string[] mac1 = mac.Split(':');
                //int b = Convert.ToInt32(mac1[5], 16) + 3;
                //mac1[5] = b.ToString("X");
                //for (int k = 0; k < mac1.Length; k++)
                //{
                //    wan_mac += mac1[k].ToUpper();
                //}
                //wan_mac = ChangeMACformat(wan_mac).ToLower();

                //AddLog("WAN mac : " + wan_mac);

                //if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                //{
                //    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                //    return false;
                //}

                //if (!received.Contains(wan_mac))
                //{
                //    if (!telnet.SendAndCheck("uci set network.wan.macaddr='" + wan_mac + "'", prompt, ref received, ats.ListItems[i].Time_Out))
                //    {
                //        AddLog("Send FAIL !");
                //        return false;
                //    }
                //    if (!telnet.SendAndCheck("uci commit network", prompt, ref received, ats.ListItems[i].Time_Out))
                //    {
                //        AddLog("Send FAIL !");
                //        return false;
                //    }
                //    if (!telnet.SendAndCheck("sync", prompt, ref received, ats.ListItems[i].Time_Out))
                //    {
                //        AddLog("Send FAIL !");
                //        return false;
                //    }
                //    if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                //    {
                //        AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                //        return false;
                //    }
                //    if (!received.Contains(wan_mac))
                //    {
                //        AddLog("Set dhcp_mac Fail !");
                //        return false;
                //    }
                //}

                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }
                //string[] line = File.ReadAllLines(received);
                //foreach (var item in line)
                //{
                //    if (string.IsNullOrEmpty(item.Trim()))
                //    {
                //        continue;
                //    }
                //    if (item.Contains("mac="))
                //    {

                //    }
                //}
                string mac = received.Substring(received.IndexOf("mac="), 21).Replace("mac=", "").Trim();
                string ethaddr = received.Substring(received.IndexOf("ethaddr="), 25).Replace("ethaddr=", "").Trim();
                string eth1addr = ethaddr.Remove(ethaddr.Length - 1) + "1";

                AddLog("Spec:");
                AddLog("mac -> " + mac);
                AddLog("ethaddr -> " + ethaddr);
                AddLog("eth1addr -> " + eth1addr);

                if (!mac.Equals(ethaddr))
                {
                    AddLog("MAC and ethaddr are not the same");
                    return false;
                }
                if (!received.Contains(eth1addr))
                {
                    AddLog("eth1addr incorrect");
                    return false;
                }
                string[] list = ats.ListItems[i].CUT0.Split(',');
                for (int j = 0; j < list.Length; j++)
                {
                    if (!received.Contains(list[j]))
                    {
                        AddLog("Loss : " + list[j]);
                        return false;
                    }
                }

                AddLog("Check dhcp_mac PASS.");
                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool Set_DHCP_MAC(int i, int retry)
        {
            try
            {
                if (ats.testmode == TestMode.Debug)
                {
                    AddLog("Debug Mode, Skip this test .");
                    ats.ListItems[i].TestValue = "";
                    return true;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                string mac = ChangeMACformat(ats.testDUT.ethernetmac).ToLower();
                string ethaddr = mac;
                string eth1addr = ethaddr.Remove(ethaddr.Length - 1) + "1";
                string eth2addr = ethaddr.Remove(ethaddr.Length - 1) + "2";
                string eth3addr = ethaddr.Remove(ethaddr.Length - 1) + "3";
                string eth4addr = ethaddr.Remove(ethaddr.Length - 1) + "4";
                string eth5addr = ethaddr.Remove(ethaddr.Length - 1) + "5";

                if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD + "'" + ethaddr + "'", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD1 + "'" + eth1addr + "'", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD2 + "'" + eth2addr + "'", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD3 + "'" + eth3addr + "'", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD4 + "'" + eth4addr + "'", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD5 + "'" + eth5addr + "'", prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                AddLog("Set dhcp_mac PASS.");
                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool Check_Calibration_Data(int i, int retry)
        {
            try
            {
                //if (ats.testmode == TestMode.Debug)
                //{
                //    AddLog("Debug Mode, Skip this test .");
                //    ats.ListItems[i].TestValue = "";
                //    return true;
                //}
                int Cali_2G_Flag = Convert.ToInt32(IO_ini.ReadIniFile(@"./Setting.ini", "IQ", "2G_Cali", "1"));
                int Cali_5G_Flag = Convert.ToInt32(IO_ini.ReadIniFile(@"./Setting.ini", "IQ", "5G_Cali", "1"));
                int Cali_6G_Flag = Convert.ToInt32(IO_ini.ReadIniFile(@"./Setting.ini", "IQ", "6G_Cali", "0"));
                string prompt = "root@eero-test:/#";
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", prompt))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }
                if (!telnet.SendAndCheck("nanddump -q -f /tmp/art.bin /dev/mtd13", "root@eero-test:/#", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                if (Cali_2G_Flag == 1)
                {
                    if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD, prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                        return false;
                    }
                    if (received.Contains(ats.ListItems[i].Spec))
                    {
                        AddLog("Check 2G Calibration data FAIL !");
                        return false;
                    }
                }

                if (Cali_5G_Flag == 1)
                {
                    if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD1, prompt, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                        return false;
                    }
                    if (received.Contains(ats.ListItems[i].Spec))
                    {
                        AddLog("Check 6G Calibration data FAIL !");
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                AddLog("Check Wifi Calibration data PASS.");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool BleStart(int i, int retry)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }


                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }

                if (!received.Contains(ats.ListItems[i].Diag_CMD))
                {
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Command1, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool BLE_Connection(int i, int retry)
        {
            try
            {
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                // For DUT setting

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }
                
                if (!telnet.SendAndCheck("cd /tmp", "tmp#", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("tftp -g -r bluetopia_4.2.1.c1_26-1_ipq.ipk 192.168.1.20", "tmp#", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("opkg install bluetopia_4.2.1.c1_26-1_ipq.ipk", "tmp#", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (received.Contains("Cannot install package bluetopia"))
                {
                    if (!telnet.SendAndCheck("opkg install bluetopia_4.2.1.c1_26-1_ipq.ipk", "tmp#", ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send command FAIL !");
                        return false;
                    }
                    if (received.Contains("Cannot install package bluetopia"))
                    {
                        AddLog("Install package bluetopia fail.");
                        return false;
                    }
                }
                if (!telnet.SendAndCheck("cd", "root@eero-test:~#", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                //For Golden setting
                
                if (!telnet_gd.LoginTelnet(ats.ListItems[i].GD_IP, "23", "", "", "#"))
                {
                    AddLog("Telnet to " + ats.ListItems[i].GD_IP + " FAIL !!!");
                    return false;
                }
                AddLog("Telnet to GD : " + ats.ListItems[i].GD_IP + " PASS.");
                if (!telnet_gd.SendAndCheck("startble", "Firmware update SUCCEEDED", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet_gd.SendAndCheck("QorvoBLETest", "Register Gatt Server BLE", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet_gd.SendAndCheck("\r\n", ">", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                Thread.Sleep(300);
                if (!telnet_gd.SendAndCheck("setscanfilter 0 0 0 4 LinuxSPPLE", ">", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet_gd.SendAndCheck("setscanfiltparam 0 0 0 16 0 0 136 40 0 100 5 100 2", ">", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet_gd.SendAndCheck("enablescanfilt 0 1", ">", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                //DUT
                if (!telnet.SendAndCheck("export BTHOST_BD_ADDR=0x112233445566", "root@eero-test:~#", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("LinuxSPPLE 1 /dev/ttyBT0 115200", "SPPLE>", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("RegisterSPPLE", "SPPLE>", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("SetPairabilityMode 1", "SPPLE>", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("ChangePairingParameters 4 1 1", "SPPLE>", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("SetConnectabilityMode 1", "SPPLE>", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet.SendAndCheck("AdvertiseLE 1", "SPPLE>", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                //Golden
                if (!telnet_gd.SendAndCheck("scan 1", "StateScanning", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }

                // Check connection on Golden
                int k = 10;
                while (k > 0)
                {
                    k--;
                    if (telnet_gd.ReceiveDataFromTelnet(1, "Peer address", ref received))
                    {
                        AddLog(received, LogType.GOLDEN);
                        break;
                    }
                    Thread.Sleep(200);
                    if (k == 1)
                    {
                        AddLog("No found Peer address...");
                        return false;
                    }
                }
                string Peer_Addr = "";
                Peer_Addr = telnet_gd.getMiddleString(received, "Peer address:", "RSSI").Trim();
                AddLog("Peer Address : " + Peer_Addr);
                string conn_cmd = "connect 0 " + Peer_Addr + " 1 2";
                if (!telnet_gd.SendAndCheck("scan 0", ">", ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send command FAIL !");
                    return false;
                }
                if (!telnet_gd.SendAndCheck(conn_cmd, "Status: 0x00", ref received, ats.ListItems[i].Time_Out))
                {
                    if (!telnet_gd.SendAndCheck(conn_cmd, "Status: 0x00", ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + conn_cmd + " FAIL !");
                        return false;
                    }
                }

                //DUT
                int c = 10;
                while (c > 0)
                {
                    c--;
                    if (telnet.ReceiveDataFromTelnet(1, "etLE_Connection_Complete with size 20", ref received))
                    {
                        AddLog(received, LogType.DUT);
                        break;
                    }
                    Thread.Sleep(200);
                    if (c == 1)
                    {
                        AddLog("Not found BLE successfully connected Key...");
                        return false;
                    }
                }

                //if (!telnet.SendAndCheck("quit", "Shutdown", ref received, ats.ListItems[i].Time_Out))
                //{
                //    AddLog("Send command FAIL !");
                //    return false;
                //}

                AddLog("BLE connection PASS.");

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
                telnet_gd.LogoutTelnet();
            }

            return false;
        }

        public bool IQFact_Version(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";

            string limit = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit;
            AddLog("Spec : " + limit);

            string IQfact_ver = Path.GetFileName(Path.GetDirectoryName(ats.IQ_Wifi_Path));
            AddLog($"IQFact version: {IQfact_ver}");

            if (IQfact_ver == limit)
            {
                AddLog("Check IQFact version PASS.");
                ats.ListItems[i].TestValue = IQfact_ver;
                return true;
            }

            AddLog("Check IQFact version FAIL.");
            return false;
        }

        private string IQlog_full = "";
        public bool RunIQScrip(int i, int retry)
        {
            ats.IQLog.Clear();
            ats.IQFailKey = "";
            ats.IQEndItem = "";
            ats.ListItems[i].TestValue = "FAIL";
            string IQ_Path = "";
            string IQ_File = "";
            string IQ_Plan = "";
            string received = "";
            string log_all = "";
            string log_output = "";
            string log_current = "";
            string log_cali = "";
            string error = "";
            string log = "";
            string type = ats.ListItems[i].Diag_CMD;
            string[] binFile = ats.ListItems[i].CUT0.Trim().Split(',');
            int timeout = ats.ListItems[i].Time_Out;
            ats.IQLog.Clear();

            try
            {
                switch (type.Trim())
                {
                    case "BLE":
                        IQ_Path = ats.IQ_BLE_Path;
                        IQ_File = ats.IQ_BLE_File;
                        IQ_Plan = ats.BLE_Testplan;
                        break;
                    case "WIFI":
                        IQ_Path = ats.IQ_Wifi_Path;
                        IQ_File = ats.IQ_Wifi_File;
                        IQ_Plan = ats.Wifi_TestPlan;
                        //if (retry == 0)
                        //{
                        //    timeout = ats.ListItems[i].Time_Out1;
                        //}
                        //else
                        //{
                        //    timeout = ats.ListItems[i].Time_Out;
                        //}
                        break;
                }

                AddLog("IQ Path : " + IQ_Path);
                AddLog("IQ File : " + IQ_File);
                AddLog("IQ Plan : " + IQ_Plan);
                log_all = IQ_Path + "\\Log\\Log_all.txt";
                log_output = IQ_Path + "\\Log\\logOutput.txt";
                log_current = IQ_Path + "\\Log\\logCurrent.txt";
                log_cali = IQ_Path + "\\Log\\TXCalDataLogFile.txt";

                if (!File.Exists(IQ_Path + "\\" + IQ_Plan))
                {
                    AddLog("IQ Script ( " + IQ_Plan + " ) not exists !");
                    return false;
                }

                #region Delete Log
                try
                {
                    if (!Directory.Exists(IQ_Path + "\\Log"))
                    {
                        Directory.CreateDirectory(IQ_Path + "\\Log");
                    }
                    if (File.Exists(log_all))
                    {
                        AddLog("Deleted Log_all.txt...");
                        File.Delete(log_all);
                    }
                    if (File.Exists(log_output))
                    {
                        AddLog("Deleted logOutput.txt...");
                        File.Delete(log_output);
                    }

                    if (File.Exists(log_cali))
                    {
                        AddLog("Deleted TXCalDataLogFile.txt...");
                        File.Delete(log_cali);
                    }

                    foreach (string f in binFile)
                    {
                        if (File.Exists(IQ_Path + "\\" + f))
                        {
                            AddLog("Deleted " + IQ_Path + "\\" + f + "...");
                            File.Delete(IQ_Path + "\\" + f);
                        }
                    }

                    string[] files = Directory.GetFiles(IQ_Path + "\\Log\\");
                    AddLog("Delete files in " + IQ_Path + "\\Log\\");
                    foreach (string file in files)
                    {
                        if (Path.GetExtension(file).Contains("iqvsa"))
                        {
                            File.Delete(file);
                        }
                    }
                }
                catch (Exception ex)
                {
                    AddLog("Delete Log Exception : " + ex.Message);
                    return false;
                }

                #endregion

                //dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, ats.ListItems[i].Time_Out);

                dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, true);

                #region waiting log

                AddLog("Wait IQ Log .... ");
                DateTime DT = DateTime.Now;

                while (DT.AddSeconds(timeout) > DateTime.Now)
                {
                    Thread.Sleep(3000);

                    if (File.Exists(log_output))
                    {
                        AddLog("Found Wifi AT logOutput.txt...");
                        FileInfo fileInfo = new FileInfo(log_output);
                        string checkFileSize = fileInfo.Length.ToString();
                        if (fileInfo.Length == 0)
                        {
                            AddLog("==> Run Over");
                            return false;
                        }
                        break;
                    }
                    else
                    {
                        if (!dos.CheckTaskProcess(IQ_File.Replace(".exe", "")))
                        {
                            AddLog(IQ_File + " not run...");
                            AddLog("Run again");

                            dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, true);

                            AddLog("Wait IQ Log .... ");
                            DT = DateTime.Now;

                            while (DT.AddSeconds(timeout) > DateTime.Now)
                            {
                                Thread.Sleep(3000);

                                if (File.Exists(log_output))
                                {
                                    AddLog("Found Wifi AT logOutput.txt...");
                                    FileInfo fileInfo = new FileInfo(log_output);
                                    string checkFileSize = fileInfo.Length.ToString();
                                    if (fileInfo.Length == 0)
                                    {
                                        AddLog("==> Run Over");
                                        return false;
                                    }
                                    break;
                                }
                                else
                                {
                                    if (!dos.CheckTaskProcess(IQ_File.Replace(".exe", "")))
                                    {
                                        AddLog(IQ_File + " not run...");
                                        break;
                                    }
                                }
                            }
                            break;
                        }
                    }
                }
                #endregion

                if (!File.Exists(log_output))
                {
                    Thread.Sleep(2000);
                    if (!File.Exists(log_output))
                    {
                        AddLog("Don't have logOutput.txt...");
                        return false;
                    }
                }

                if (!File.Exists(log_all))
                {
                    Thread.Sleep(2000);
                    if (!File.Exists(log_all))
                    {
                        AddLog("Don't have Log_all.txt...");
                        return false;
                    }
                }

                log = common.ParseIQLog(log_all, ref error);

                if (error != "")
                {
                    AddLog("Parse IQ Log error : " + error);
                    AddLog("Kill Process : IQfactRun_Console, cmd, notepad,...");
                    dos.TerminateProcess();
                    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                    dos.KillTaskProcess("cmd");
                    dos.KillTaskProcess("notepad");
                    AddLog("Parse log_all again...");
                    log = common.ParseIQLog(log_all, ref error);
                    if (error != "")
                    {
                        AddLog("Parse IQ Log error : " + error);
                        AddLog("Change to parse log_output...");
                        log = common.ParseIQLog(log_output, ref error);
                        if (error != "")
                        {
                            ats.parselog_error = true;
                            AddLog("Parse IQ Log error : " + error);
                            return false;
                        }
                    }
                }
                
                ats.ListItems[i].TestValue = "PASS";
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                #region backup log file & Generate IQ Log

                if (string.IsNullOrEmpty(ats.testDUT.mlbsn))
                {
                    ats.testDUT.mlbsn = "GGB4500000000000";
                }
                if (!Directory.Exists(IQ_Path + "\\Log\\PASS"))
                {
                    Directory.CreateDirectory(IQ_Path + "\\Log\\PASS");
                }
                if (!Directory.Exists(IQ_Path + "\\Log\\FAIL"))
                {
                    Directory.CreateDirectory(IQ_Path + "\\Log\\FAIL");
                }

                string IQ_result = "";
                if (File.Exists(log_all))
                {
                    string sReadAll = log;
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    if (sReadAll.Contains("*  P A S S  *"))
                    {
                        AddLog("Backup Pass Log...");
                        IQ_result = "PASS";
                    }
                    else if (sReadAll.Contains("*  F A I L  *"))
                    {
                        AddLog("Copy Fail Log...");
                        IQ_result = "FAIL";
                    }
                    else
                    {
                        AddLog("Copy Fail Log...");
                        IQ_result = "FAIL";
                    }

                    string log_file = "";
                    if (ats.mo_1p == "1")
                    {
                        log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_1P.txt";
                    }
                    else
                    {
                        log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + ".txt";
                    }
                    File.Copy(log_all, log_file, true);

                    if (type == "WIFI" && File.Exists(log_cali))
                    {
                        if (ats.mo_1p == "1")
                        {
                            log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_Calibration_1P.txt";
                        }
                        else
                        {
                            log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_Calibration.txt";
                        }
                        File.Copy(log_cali, log_file, true);
                        ats.Cali_Log = log_file;
                    }

                    #region Generate IQ Log
                    try
                    {
                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].ItemName + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;
                        if (sReadAll == "")
                        {
                            sReadAll = File.ReadAllText(log_all);
                            ats.GenerateIQLog(file_name, sReadAll, type);
                        }
                        else
                        {
                            ats.GenerateIQLog(file_name, sReadAll, type);
                        }
                    }
                    catch (Exception ex)
                    {
                        AddLog("Generate IQ log file exception : " + ex.Message);
                    }
                    #endregion
                }
                //AddLog("Log IQ Full :" + IQlog_full);

                #endregion

                dos.TerminateProcess();
                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                dos.KillTaskProcess("cmd");
            }

            return false;
        }

        public bool RunIQScrip_RealTime(int i, int retry)
        {
            ats.IQLog.Clear();
            ats.IQFailKey = "";
            ats.IQEndItem = "";
            ats.ListItems[i].TestValue = "FAIL";
            string IQ_Path = "";
            string IQ_File = "";
            string IQ_Plan = "";
            string received = "";
            string log_all = "";
            string log_output = "";
            string log_cali = "";
            string log_cali_rx = "";
            string log_cali_xtal = "";
            string IQ_result = "";
            string type = ats.ListItems[i].Diag_CMD;
            string[] binFile = ats.ListItems[i].CUT0.Trim().Split(',');
            ats.IQLog.Clear();

            try
            {
                switch (type.Trim())
                {
                    case "BLE":
                        IQ_Path = ats.IQ_BLE_Path;
                        IQ_File = ats.IQ_BLE_File;
                        IQ_Plan = ats.BLE_Testplan;
                        break;
                    case "WIFI":
                        IQ_Path = ats.IQ_Wifi_Path;
                        IQ_File = ats.IQ_Wifi_File;
                        IQ_Plan = ats.Wifi_TestPlan;
                        break;
                }

                AddLog("IQ Path : " + IQ_Path);
                AddLog("IQ File : " + IQ_File);
                AddLog("IQ Plan : " + IQ_Plan);
                log_all = IQ_Path + "\\Log\\Log_all.txt";
                log_output = IQ_Path + "\\Log\\logOutput.txt";
                log_cali = IQ_Path + "\\Log\\TXCalDataLogFile.txt";
                log_cali_rx = IQ_Path + "\\Log\\RXCalDataLogFile.txt";
                log_cali_xtal = IQ_Path + "\\Log\\XTALCalDataLogFile.txt";

                if (!File.Exists(IQ_Path + "\\" + IQ_Plan))
                {
                    AddLog("IQ Script ( " + IQ_Plan + " ) not exists !");
                    return false;
                }

                #region Delete Log
                try
                {
                    if (!Directory.Exists(IQ_Path + "\\Log"))
                    {
                        Directory.CreateDirectory(IQ_Path + "\\Log");
                    }
                    if (File.Exists(log_all))
                    {
                        AddLog("Deleted Log_all.txt...");
                        File.Delete(log_all);
                    }
                    if (File.Exists(log_output))
                    {
                        AddLog("Deleted logOutput.txt...");
                        File.Delete(log_output);
                    }
                    if (File.Exists(log_cali))
                    {
                        AddLog("Deleted TXCalDataLogFile.txt...");
                        File.Delete(log_cali);
                    }

                    if (File.Exists(log_cali_rx))
                    {
                        AddLog("Deleted RXCalDataLogFile.txt...");
                        File.Delete(log_cali_rx);
                    }

                    if (File.Exists(log_cali_xtal))
                    {
                        AddLog("Deleted XTALCalDataLogFile.txt...");
                        File.Delete(log_cali_xtal);
                    }
                    if (File.Exists(IQ_Path + "\\log.txt"))
                    {
                        AddLog("Deleted log.txt...");
                        File.Delete(IQ_Path + "\\log.txt");
                    }
                    foreach (string f in binFile)
                    {
                        if (File.Exists(IQ_Path + "\\" + f))
                        {
                            AddLog("Deleted " + IQ_Path + "\\" + f + "...");
                            File.Delete(IQ_Path + "\\" + f);
                        }
                    }

                    string[] files = Directory.GetFiles(IQ_Path + "\\Log\\");
                    AddLog("Deleted files in " + IQ_Path + "\\Log\\");
                    foreach (string file in files)
                    {
                        if (Path.GetExtension(file).Contains("iqvsa"))
                        {
                            File.Delete(file);
                        }
                    }
                }
                catch (Exception ex)
                {
                    AddLog("Delete Log Exception : " + ex.Message);
                    return false;
                }

                #endregion

                if (!dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, true))
                {
                    if (!dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, true))
                    {
                        AddLog("Run script fail.");
                        return false;
                    }
                }
                ats.TopMost = true;
                #region read log.txt
                //string log = IQ_Path + "\\log.txt";
                for (int t = 0; t < 30; t++)
                {
                    Thread.Sleep(100);
                    if (File.Exists(log_all))
                    {
                        break;
                    }
                }
                if (!File.Exists(log_all))
                {
                    for (int t = 0; t < 30; t++)
                    {
                        Thread.Sleep(100);
                        if (File.Exists(log_all))
                        {
                            break;
                        }
                    }
                }
                if (!File.Exists(log_all))
                {
                    dos.TerminateProcess();
                    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                    dos.KillTaskProcess("cmd");
                    dos.KillTaskProcess("Control_RFSwitch");
                    if (!dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, true))
                    {
                        if (!dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, true))
                        {
                            AddLog("Run script fail.");
                            return false;
                        }
                    }

                    //string log = IQ_Path + "\\log.txt";
                    for (int t = 0; t < 30; t++)
                    {
                        Thread.Sleep(100);
                        if (File.Exists(log_all))
                        {
                            break;
                        }
                    }
                    if (!File.Exists(log_all))
                    {
                        for (int t = 0; t < 30; t++)
                        {
                            Thread.Sleep(100);
                            if (File.Exists(log_all))
                            {
                                break;
                            }
                        }
                    }
                    if (!File.Exists(log_all))
                    {
                        AddLog("Not found: " + log_all);
                        return false;
                    }
                }
                if (!common.checkIQRun(log_all, ats.ListItems[i].CUT1, ats.ListItems[i].Time_Out))
                {
                    AddLog("checkIQRun FAIL");
                    dos.TerminateProcess();
                    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                    dos.KillTaskProcess("cmd");
                    dos.KillTaskProcess("Control_RFSwitch");

                    #region backup log file & Generate IQ Log

                    if (!Directory.Exists(IQ_Path + "\\Log\\PASS"))
                    {
                        Directory.CreateDirectory(IQ_Path + "\\Log\\PASS");
                    }
                    if (!Directory.Exists(IQ_Path + "\\Log\\FAIL"))
                    {
                        Directory.CreateDirectory(IQ_Path + "\\Log\\FAIL");
                    }

                    if (File.Exists(log_all))
                    {
                        string sReadAll = File.ReadAllText(log_all);
                        string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                        if (sReadAll.Contains("*  P A S S  *"))
                        {
                            AddLog("Backup Pass Log...");
                            IQ_result = "PASS";
                        }
                        else if (sReadAll.Contains("*  F A I L  *"))
                        {
                            AddLog("Copy Fail Log...");
                            IQ_result = "FAIL";
                        }
                        else
                        {
                            AddLog("IQ Time out...");
                            AddLog("Copy Fail Log...");
                            IQ_result = "FAIL";
                        }

                        string log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + ".txt";

                        File.Copy(log_all, log_file, true);

                        #region Generate IQ Log
                        try
                        {
                            string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].ItemName + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;
                            ats.GenerateIQLog(file_name, sReadAll, type);
                        }
                        catch (Exception ex)
                        {
                            AddLog("Generate IQ log file exception : " + ex.Message);
                        }
                        #endregion
                    }
                    #endregion

                    return false;
                }
                #endregion

                ats.ListItems[i].TestValue = "PASS";
                return true;
            }
            catch (Exception ex)
            {
                AddLog("RunIQScrip have exception..");
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                ats.TopMost = false;
                if (type == "WIFI" && File.Exists(log_cali))
                {
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    string log_file = "";
                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_TX_Calibration.txt";
                    File.Copy(log_cali, log_file, true);
                    ats.Cali_Log = log_file;
                }
                if (type == "WIFI" && File.Exists(log_cali_rx))
                {
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    string log_file = "";
                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_RX_Calibration.txt";
                    File.Copy(log_cali_rx, log_file, true);
                    ats.RX_Cali_Log = log_file;
                }
                if (type == "WIFI" && File.Exists(log_cali_xtal))
                {
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    string log_file = "";
                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_XTAL_Calibration.txt";
                    File.Copy(log_cali_xtal, log_file, true);
                    ats.Xtal_Cali_Log = log_file;
                }
            }
            return false;
        }
        public bool ParseIQLog_RealTime_SRF_SWEEP(int i, int retry)
        {
            ats.IQLog.Clear();
            ats.ListItems[i].TestValue = "FAIL";
            string IQ_Path = "";
            string IQ_File = "";
            //string IQ_Path = "D:";
            string type = ats.ListItems[i].Diag_CMD;
            string error = "";
            string log = "";
            string log_all = "";
            string log_output = "";
            string received = "";
            string sign = ats.ListItems[i].KeyWord;

            string log_cali = "";
            string log_cali_rx = "";
            string log_cali_xtal = "";


            try
            {
                switch (type.Trim())
                {
                    case "BLE":
                        IQ_Path = ats.IQ_BLE_Path;
                        IQ_File = ats.IQ_BLE_File;
                        break;
                    case "WIFI":
                        IQ_Path = ats.IQ_Wifi_Path;
                        IQ_File = ats.IQ_Wifi_File;
                        break;
                }

                log_all = IQ_Path + "\\Log\\Log_all.txt";
                log_output = IQ_Path + "\\Log\\logOutput.txt";

                log_cali = IQ_Path + "\\Log\\TXCalDataLogFile.txt";
                log_cali_rx = IQ_Path + "\\Log\\RXCalDataLogFile.txt";
                log_cali_xtal = IQ_Path + "\\Log\\XTALCalDataLogFile.txt";

                //string cmd = "cat /sys/devices/virtual/thermal/thermal_zone3/temp";
                //string cmd1 = "cat /sys/class/net/wifi1/thermal/temp";
                #region Send jamming cmd
                //if (ats.ListItems[i].CUT0 == "1")
                //{
                //    string[] cuts = { ats.ListItems[i].CUT1, ats.ListItems[i].CUT2, ats.ListItems[i].CUT3, ats.ListItems[i].CUT4, ats.ListItems[i].CUT5, ats.ListItems[i].CUT6, ats.ListItems[i].CUT7,
                //                     ats.ListItems[i].CUT8, ats.ListItems[i].CUT9, ats.ListItems[i].CUT10, ats.ListItems[i].CUT11, ats.ListItems[i].CUT12, ats.ListItems[i].CUT13, ats.ListItems[i].CUT14,
                //                     ats.ListItems[i].CUT15, ats.ListItems[i].CUT16, ats.ListItems[i].CUT17, ats.ListItems[i].CUT18, ats.ListItems[i].CUT19 };

                //    string[] cmds = { ats.ListItems[i].Command1, ats.ListItems[i].Command2, ats.ListItems[i].Command3, ats.ListItems[i].Command4, ats.ListItems[i].Command5, ats.ListItems[i].Command6
                //                     , ats.ListItems[i].Command7, ats.ListItems[i].Command8, ats.ListItems[i].Command9, ats.ListItems[i].Command10, ats.ListItems[i].Command11, ats.ListItems[i].Command12
                //                     , ats.ListItems[i].Command13, ats.ListItems[i].Command14, ats.ListItems[i].Command15, ats.ListItems[i].Command16, ats.ListItems[i].Command17, ats.ListItems[i].Command18, ats.ListItems[i].Command19 };

                //    string[] diags = { ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Diag_CMD2, ats.ListItems[i].Diag_CMD3, ats.ListItems[i].Diag_CMD4, ats.ListItems[i].Diag_CMD5, ats.ListItems[i].Diag_CMD6
                //                      , ats.ListItems[i].Diag_CMD7, ats.ListItems[i].Diag_CMD8, ats.ListItems[i].Diag_CMD9, ats.ListItems[i].Diag_CMD10, ats.ListItems[i].Diag_CMD11, ats.ListItems[i].Diag_CMD12
                //                      , ats.ListItems[i].Diag_CMD13, ats.ListItems[i].Diag_CMD14, ats.ListItems[i].Diag_CMD15, ats.ListItems[i].Diag_CMD16, ats.ListItems[i].Diag_CMD17, ats.ListItems[i].Diag_CMD18, ats.ListItems[i].Diag_CMD19 };

                //    for (int j = 0; j < cuts.Length; j++)
                //    {
                //        string cut = cuts[j];
                //        string cmd = cmds[j];
                //        string diag = diags[j];

                //        if (!string.IsNullOrEmpty(cut))
                //        {
                //            if (common.checkIQRun2(log_all, cut, ats.ListItems[i].Time_Out1))
                //            {
                //                if (j != 0) telnet.LogoutTelnet();

                //                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                //                {
                //                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                //                    {
                //                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                //                        return false;
                //                    }
                //                }

                //                AddLog("Telnet DUT Pass.");

                //                if (cmd.Contains("CtrlC"))
                //                {
                //                    AddLog("Send Ctrl C");
                //                    byte[] ctrlC = { 0x03 };
                //                    string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                //                    telnet.SendCommandToTelnet(ctrlCString);
                //                    telnet.SendCommandToTelnet(ctrlCString);
                //                    if (!telnet.SendAndCheck(ctrlCString, diag, ref received, 5))
                //                    {
                //                        if (!telnet.SendAndCheck(ctrlCString, diag, ref received, 5))
                //                        {
                //                            AddLog("Send " + cmd + " FAIL !");
                //                            return false;
                //                        }
                //                    }
                //                }
                //                else
                //                {
                //                    if (!telnet.SendAndCheck(cmd, diag, ref received, ats.ListItems[i].Time_Out1))
                //                    {
                //                        if (!telnet.SendAndCheck(cmd, diag, ref received, ats.ListItems[i].Time_Out1))
                //                        {
                //                            AddLog("Send " + cmd + " FAIL !");
                //                            return false;
                //                        }
                //                    }
                //                }
                //            }
                //            else
                //            {
                //                AddLog("No see key :" + cut);
                //                return false;
                //            }
                //        }
                //    }

                //}

                if (ats.ListItems[i].CUT0 == "1")
                {
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT1))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT1, ats.ListItems[i].Time_Out1))
                        {
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            //AddLog("Command1: " + ats.ListItems[i].Command1);
                            string cmd1 = ats.ListItems[i].Command1;
                            if (cmd1.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD1, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD1, ref received, 5))
                                    {
                                        AddLog("Send " + cmd1 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd1, ats.ListItems[i].Diag_CMD1, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd1, ats.ListItems[i].Diag_CMD1, ref received, 5))
                                    {
                                        AddLog("Send " + cmd1 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT1);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT2))
                    {

                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT2, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            //AddLog("Command2: " + ats.ListItems[i].Command2);
                            string cmd2 = ats.ListItems[i].Command2;
                            if (cmd2.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD2, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD2, ref received, 5))
                                    {
                                        AddLog("Send " + cmd2 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd2, ats.ListItems[i].Diag_CMD2, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd2, ats.ListItems[i].Diag_CMD2, ref received, 5))
                                    {
                                        AddLog("Send " + cmd2 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT2);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT3))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT3, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            //AddLog("Command3: " + ats.ListItems[i].Command3);
                            string cmd3 = ats.ListItems[i].Command3;
                            if (cmd3.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD3, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD3, ref received, 5))
                                    {
                                        AddLog("Send " + cmd3 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd3, ats.ListItems[i].Diag_CMD3, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd3, ats.ListItems[i].Diag_CMD3, ref received, 5))
                                    {
                                        AddLog("Send " + cmd3 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT3);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT4))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT4, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd4 = ats.ListItems[i].Command4;
                            if (cmd4.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD4, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD4, ref received, 5))
                                    {
                                        AddLog("Send " + cmd4 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd4, ats.ListItems[i].Diag_CMD4, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd4, ats.ListItems[i].Diag_CMD4, ref received, 5))
                                    {
                                        AddLog("Send " + cmd4 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT4);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT5))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT5, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd5 = ats.ListItems[i].Command5;
                            if (cmd5.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD5, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD5, ref received, 5))
                                    {
                                        AddLog("Send " + cmd5 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd5, ats.ListItems[i].Diag_CMD5, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd5, ats.ListItems[i].Diag_CMD5, ref received, 5))
                                    {
                                        AddLog("Send " + cmd5 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT5);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT6))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT6, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd6 = ats.ListItems[i].Command6;
                            if (cmd6.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD6, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD6, ref received, 5))
                                    {
                                        AddLog("Send " + cmd6 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd6, ats.ListItems[i].Diag_CMD6, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd6, ats.ListItems[i].Diag_CMD6, ref received, 5))
                                    {
                                        AddLog("Send " + cmd6 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT6);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT7))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT7, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd7 = ats.ListItems[i].Command7;

                            if (cmd7.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD7, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD7, ref received, 5))
                                    {
                                        AddLog("Send " + cmd7 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd7, ats.ListItems[i].Diag_CMD7, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd7, ats.ListItems[i].Diag_CMD7, ref received, 5))
                                    {
                                        AddLog("Send " + cmd7 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT7);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT8))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT8, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd8 = ats.ListItems[i].Command8;
                            if (cmd8.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD8, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD8, ref received, 5))
                                    {
                                        AddLog("Send " + cmd8 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd8, ats.ListItems[i].Diag_CMD8, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd8, ats.ListItems[i].Diag_CMD8, ref received, 5))
                                    {
                                        AddLog("Send " + cmd8 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT8);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT9))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT9, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd9 = ats.ListItems[i].Command9;
                            if (cmd9.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD9, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD9, ref received, 5))
                                    {
                                        AddLog("Send " + cmd9 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd9, ats.ListItems[i].Diag_CMD9, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd9, ats.ListItems[i].Diag_CMD9, ref received, 5))
                                    {
                                        AddLog("Send " + cmd9 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT9);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT10))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT10, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd10 = ats.ListItems[i].Command10;
                            if (cmd10.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD10, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD10, ref received, 5))
                                    {
                                        AddLog("Send " + cmd10 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd10, ats.ListItems[i].Diag_CMD10, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd10, ats.ListItems[i].Diag_CMD10, ref received, 5))
                                    {
                                        AddLog("Send " + cmd10 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT10);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT11))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT11, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd11 = ats.ListItems[i].Command11;
                            if (cmd11.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD11, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD11, ref received, 5))
                                    {
                                        AddLog("Send " + cmd11 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd11, ats.ListItems[i].Diag_CMD11, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd11, ats.ListItems[i].Diag_CMD11, ref received, 5))
                                    {
                                        AddLog("Send " + cmd11 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT11);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT12))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT12, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd12 = ats.ListItems[i].Command12;
                            if (cmd12.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD12, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD12, ref received, 5))
                                    {
                                        AddLog("Send " + cmd12 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd12, ats.ListItems[i].Diag_CMD12, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd12, ats.ListItems[i].Diag_CMD12, ref received, 5))
                                    {
                                        AddLog("Send " + cmd12 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT12);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT13))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT13, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd13 = ats.ListItems[i].Command13;
                            if (cmd13.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD13, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD13, ref received, 5))
                                    {
                                        AddLog("Send " + cmd13 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd13, ats.ListItems[i].Diag_CMD13, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd13, ats.ListItems[i].Diag_CMD13, ref received, 5))
                                    {
                                        AddLog("Send " + cmd13 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT13);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT14))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT14, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd14 = ats.ListItems[i].Command14;
                            if (cmd14.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD14, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD14, ref received, 5))
                                    {
                                        AddLog("Send " + cmd14 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd14, ats.ListItems[i].Diag_CMD14, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd14, ats.ListItems[i].Diag_CMD14, ref received, 5))
                                    {
                                        AddLog("Send " + cmd14 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT14);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT15))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT15, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd15 = ats.ListItems[i].Command15;
                            if (cmd15.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD15, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD15, ref received, 5))
                                    {
                                        AddLog("Send " + cmd15 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd15, ats.ListItems[i].Diag_CMD15, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd15, ats.ListItems[i].Diag_CMD15, ref received, 5))
                                    {
                                        AddLog("Send " + cmd15 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT15);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT16))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT16, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd16 = ats.ListItems[i].Command16;
                            if (cmd16.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD16, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD16, ref received, 5))
                                    {
                                        AddLog("Send " + cmd16 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd16, ats.ListItems[i].Diag_CMD16, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd16, ats.ListItems[i].Diag_CMD16, ref received, 5))
                                    {
                                        AddLog("Send " + cmd16 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT16);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT17))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT17, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd17 = ats.ListItems[i].Command17;
                            if (cmd17.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD17, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD17, ref received, 5))
                                    {
                                        AddLog("Send " + cmd17 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd17, ats.ListItems[i].Diag_CMD17, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd17, ats.ListItems[i].Diag_CMD17, ref received, 5))
                                    {
                                        AddLog("Send " + cmd17 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT17);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT18))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT18, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd18 = ats.ListItems[i].Command18;
                            if (cmd18.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD18, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD18, ref received, 5))
                                    {
                                        AddLog("Send " + cmd18 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd18, ats.ListItems[i].Diag_CMD18, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd18, ats.ListItems[i].Diag_CMD18, ref received, 5))
                                    {
                                        AddLog("Send " + cmd18 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT18);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT19))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT19, ats.ListItems[i].Time_Out1))
                        {
                            telnet.LogoutTelnet();
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }
                            AddLog("Telnet DUT Pass.");
                            string cmd19 = ats.ListItems[i].Command19;
                            if (cmd19.Contains("CtrlC"))
                            {
                                AddLog("Send Ctrl C");
                                byte[] ctrlC = { 0x03 };
                                string ctrlCString = Encoding.ASCII.GetString(ctrlC);
                                //telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                telnet.SendCommandToTelnet(ctrlCString);
                                if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD19, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(ctrlCString, ats.ListItems[i].Diag_CMD19, ref received, 5))
                                    {
                                        AddLog("Send " + cmd19 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(cmd19, ats.ListItems[i].Diag_CMD19, ref received, 5))
                                {
                                    if (!telnet.SendAndCheck(cmd19, ats.ListItems[i].Diag_CMD19, ref received, 5))
                                    {
                                        AddLog("Send " + cmd19 + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT19);
                            return false;
                        }
                    }
                }

                #endregion
                #region waiting log

                AddLog("Wait logOutput.txt .... ");
                DateTime DT = DateTime.Now;
                while (DT.AddSeconds(ats.ListItems[i].Time_Out) > DateTime.Now)
                {

                    Thread.Sleep(1000);
                    if (File.Exists(log_output))
                    {
                        AddLog("Found Wifi AT logOutput.txt...");
                        FileInfo fileInfo = new FileInfo(log_all);
                        string checkFileSize = fileInfo.Length.ToString();
                        if (fileInfo.Length == 0)
                        {
                            AddLog("==> No data in Log_all.txt");
                            return false;
                        }
                        break;
                    }
                    else
                    {
                        if (!dos.CheckTaskProcess(IQ_File.Replace(".exe", "")))
                        {
                            break;
                        }
                    }
                }

                #endregion


                if (!File.Exists(log_output))
                {
                    AddLog("Not Found logOutput.txt...");
                    //return false;
                }

                if (!File.Exists(log_all))
                {
                    AddLog("Don't have Log_all.txt...");
                    return false;
                }

                log = common.ParseIQLog(log_all, ref error);

                if (error != "")
                {
                    AddLog("Parse IQ Log error : " + error);
                    AddLog("Try Parse log again.");
                    dos.KillTaskProcess("notepad");
                    Thread.Sleep(1000);
                    log = common.ParseIQLog(log_all, ref error);
                    if (error != "")
                    {
                        AddLog("Parse IQ Log error : " + error);
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                #region backup log file & Generate IQ Log

                if (!Directory.Exists(IQ_Path + "\\Log\\PASS"))
                {
                    Directory.CreateDirectory(IQ_Path + "\\Log\\PASS");
                }
                if (!Directory.Exists(IQ_Path + "\\Log\\FAIL"))
                {
                    Directory.CreateDirectory(IQ_Path + "\\Log\\FAIL");
                }

                string IQ_result = "";
                if (File.Exists(log_all))
                {
                    string sReadAll = log;
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    if (sReadAll.Contains("*  P A S S  *"))
                    {
                        AddLog("Backup Pass Log...");
                        IQ_result = "PASS";
                    }
                    else if (sReadAll.Contains("*  F A I L  *"))
                    {
                        AddLog("Copy Fail Log...");
                        IQ_result = "FAIL";
                    }
                    else
                    {
                        AddLog("IQ Time out...");
                        AddLog("Copy Fail Log...");
                        IQ_result = "FAIL";
                    }

                    string log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + ".txt";

                    File.Copy(log_all, log_file, true);

                    #region Generate IQ Log
                    try
                    {
                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].ItemName + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;
                        ats.GenerateIQLog(file_name, sReadAll, type);
                    }
                    catch (Exception ex)
                    {
                        AddLog("Generate IQ log file exception : " + ex.Message);
                    }
                    #endregion

                    #region Parse sweep log
                    if (ats.checkBox_parselog.Checked)
                    {
                        AddLog("Parsing log...");
                        try
                        {
                            InitializeExcel();
                            string[] lines = File.ReadAllLines(log_all);

                            string[] items_new = new string[] { "RX_SWEEP_VERIFY" };

                            string[] uniqueItems = new string[] { "SENS_POWER_LEVEL_DBM" };

                            string title = "";
                            string subtitle = "";

                            int index = 0;

                            foreach (string line in lines)
                            {
                                if (string.IsNullOrEmpty(line.Trim()))
                                {
                                    continue;
                                }
                                if (line.EndsWith("_________________"))
                                {
                                    if (items_new.Any(item => (line.Contains(item))))
                                    {
                                        title = line;
                                    }
                                }
                                if (uniqueItems.Any(item => line.Contains(item)))
                                {
                                    index++;
                                    string end_item = uniqueItems.FirstOrDefault(item => line.Contains(item));
                                    subtitle = end_item;
                                    int colonIndex = line.IndexOf(':');
                                    string value = line.Substring(colonIndex + 1).Trim();
                                    value = value.Split(' ')[0];
                                    AddToExcel_Single(title, subtitle, value, index);
                                }
                            }
                            #region save to excel
                            string savePath = IQ_Path + "\\Log\\" + ats.testDUT.mlbsn + "_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xlsx";

                            if (!string.IsNullOrEmpty(savePath))
                            {
                                workbook.SaveAs(savePath);
                                excelApp.Visible = true;

                                IntPtr excelHandle = new IntPtr(excelApp.Hwnd);
                                ShowWindow(excelHandle, SW_RESTORE);
                                SetForegroundWindow(excelHandle);
                            }

                            releaseObject(workbook);
                            releaseObject(excelApp);
                            AddLog("Parse log done.");
                            #endregion
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(ex.Message + "\r\n" + ex.StackTrace);
                        }
                    }
                    #endregion
                }

                if (type == "WIFI" && File.Exists(log_cali))
                {
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    string log_file = "";
                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_TX_Calibration.txt";
                    File.Copy(log_cali, log_file, true);
                    ats.Cali_Log = log_file;
                }
                if (type == "WIFI" && File.Exists(log_cali_rx))
                {
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    string log_file = "";
                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_RX_Calibration.txt";
                    File.Copy(log_cali_rx, log_file, true);
                    ats.RX_Cali_Log = log_file;
                }
                if (type == "WIFI" && File.Exists(log_cali_xtal))
                {
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    string log_file = "";
                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_XTAL_Calibration.txt";
                    File.Copy(log_cali_xtal, log_file, true);
                    ats.Xtal_Cali_Log = log_file;
                }

                #endregion

                dos.TerminateProcess();
                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                dos.KillTaskProcess("cmd");
                dos.KillTaskProcess("Control_RFSwitch");
                telnet.LogoutTelnet();
            }

            return false;
        }
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        private const int SW_RESTORE = 9;
        private Excel.Application excelApp;
        private Excel.Workbook workbook;
        private void InitializeExcel()
        {
            // Khởi tạo ứng dụng Excel
            excelApp = new Excel.Application();
            workbook = excelApp.Workbooks.Add();
        }
        private void AddToExcel_Single(string title, string subtitle, string values, int index)
        {
            Excel.Worksheet worksheet = workbook.Sheets[1];

            // Ghi dữ liệu vào dòng tiêu đề đầu tiên (title)
            worksheet.Cells[1, index] = title;
            worksheet.Cells[2, index] = subtitle;

            // Ghi dữ liệu từ danh sách values vào các dòng tiếp theo
            worksheet.Cells[3, index] = values;
        }
        private void releaseObject(object obj)
        {
            try
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(obj);
                obj = null;
            }
            catch (Exception ex)
            {
                obj = null;
                MessageBox.Show("Exception Occured while releasing object " + ex.ToString());
            }
            finally
            {
                GC.Collect();
            }
        }
        public bool WaitIQ_byKey(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string IQ_Path = "";
            string IQ_File = "";
            string IQ_Plan = "";
            string received = "";
            string log_all = "";
            string log_output = "";
            string type = ats.ListItems[i].Diag_CMD;
            string[] binFile = ats.ListItems[i].CUT0.Trim().Split(',');
            ats.IQLog.Clear();

            try
            {
                switch (type.Trim())
                {
                    case "BLE":
                        IQ_Path = ats.IQ_BLE_Path;
                        IQ_File = ats.IQ_BLE_File;
                        IQ_Plan = ats.BLE_Testplan;
                        break;
                    case "WIFI":
                        IQ_Path = ats.IQ_Wifi_Path;
                        IQ_File = ats.IQ_Wifi_File;
                        IQ_Plan = ats.Wifi_TestPlan;
                        break;
                }

                log_all = IQ_Path + "\\Log\\Log_all.txt";
                log_output = IQ_Path + "\\Log\\logOutput.txt";

                #region read log.txt
                //string log = IQ_Path + "\\log.txt";
                for (int t = 0; t < 30; t++)
                {
                    Thread.Sleep(100);
                    if (File.Exists(log_all))
                    {
                        break;
                    }
                }
                if (!File.Exists(log_all))
                {
                    for (int t = 0; t < 30; t++)
                    {
                        Thread.Sleep(100);
                        if (File.Exists(log_all))
                        {
                            break;
                        }
                    }
                }
                if (!common.checkIQRun_Sweep(log_all, ats.ListItems[i].CUT1, ats.ListItems[i].Time_Out))
                {
                    AddLog("checkIQRun FAIL");
                    dos.TerminateProcess();
                    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                    dos.KillTaskProcess("cmd");
                    dos.KillTaskProcess("Control_RFSwitch");

                    #region backup log file & Generate IQ Log

                    if (!Directory.Exists(IQ_Path + "\\Log\\PASS"))
                    {
                        Directory.CreateDirectory(IQ_Path + "\\Log\\PASS");
                    }
                    if (!Directory.Exists(IQ_Path + "\\Log\\FAIL"))
                    {
                        Directory.CreateDirectory(IQ_Path + "\\Log\\FAIL");
                    }

                    string IQ_result = "";
                    if (File.Exists(log_all))
                    {
                        string sReadAll = File.ReadAllText(log_all);
                        string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                        if (sReadAll.Contains("*  P A S S  *"))
                        {
                            AddLog("Backup Pass Log...");
                            IQ_result = "PASS";
                        }
                        else if (sReadAll.Contains("*  F A I L  *"))
                        {
                            AddLog("Copy Fail Log...");
                            IQ_result = "FAIL";
                        }
                        else
                        {
                            AddLog("IQ Time out...");
                            AddLog("Copy Fail Log...");
                            IQ_result = "FAIL";
                        }

                        string log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + ".txt";

                        File.Copy(log_all, log_file, true);

                        #region Generate IQ Log
                        try
                        {
                            string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].ItemName + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;
                            ats.GenerateIQLog(file_name, sReadAll, type);
                        }
                        catch (Exception ex)
                        {
                            AddLog("Generate IQ log file exception : " + ex.Message);
                        }
                        #endregion
                    }

                    #endregion

                    return false;
                }
                #endregion

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                AddLog("RunIQScrip have exception..");
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {

            }

            return false;
        }
        public bool ParseIQLog(int i, int retry)
        {
            try
            {
                ats.IQLog.Clear();
                ats.ListItems[i].TestValue = "FAIL";
                string IQ_Path = "";
                ats.retest_Xtalcal = false;
                //string IQ_Path = "D:";
                string type = ats.ListItems[i].Diag_CMD;
                switch (type.Trim())
                {
                    case "BLE":
                        IQ_Path = ats.IQ_BLE_Path;
                        break;
                    case "WIFI":
                        IQ_Path = ats.IQ_Wifi_Path;
                        break;
                }

                string log_all = IQ_Path + "\\Log\\Log_all.txt";
                string log_output = IQ_Path + "\\Log\\logOutput.txt";

                string error = "";
                string log = common.ParseIQLog(log_all, ref error);

                if (error != "")
                {
                    AddLog("Parse IQ Log error : " + error);
                    return false;
                }

                if (ats.IQFailKey != "")
                {
                    if (ats.IQFailKey.Contains("CONNECT_IQ_TESTER") || ats.IQFailKey.Contains("INSERT_DUT") || ats.IQFailKey.Contains("INITIALIZE_DUT") || ats.IQFailKey.Contains("LOAD_PATH_LOSS_TABLE") || ats.IQFailKey.Contains("SET_INSTANCE") || ats.IQFailKey.Contains("SET_PHY_ID") || ats.IQFailKey.Contains("XTAL_CALIBRATION"))
                    //if (ats.IQFailKey.Contains("CONNECT_IQ_TESTER") || ats.IQFailKey.Contains("INSERT_DUT") || ats.IQFailKey.Contains("INITIALIZE_DUT") || ats.IQFailKey.Contains("LOAD_PATH_LOSS_TABLE") || ats.IQFailKey.Contains("SET_INSTANCE") || ats.IQFailKey.Contains("SET_PHY_ID"))
                    {
                        AddLog("IQ Log Failed Item : " + ats.IQFailKey);
                        string error_des = ats.IQFailKey.Substring(ats.IQFailKey.IndexOf(".") + 1).Trim();
                        ats.SetErrorCode(error_des);
                        return false;
                    }
                    #region XTAL resend cmds then retest
                    //if (ats.IQFailKey.Contains("XTAL_CALIBRATION"))
                    //{
                    //    AddLog("Fail item: " + ats.IQFailKey);
                    //    AddLog("Retest again.");
                    //    ats.retest_Xtalcal = true;

                    //    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    //    {
                    //        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    //        {
                    //            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    //            return false;
                    //        }
                    //    }
                    //    AddLog("Telnet DUT Pass.");

                    //    //send wifi start
                    //    string received = "";
                    //    string file = ats.ListItems[i].Command.Trim();
                    //    if (!File.Exists(file))
                    //    {
                    //        AddLog("Don't have " + file);
                    //        return false;
                    //    }

                    //    List<string> cmd = File.ReadAllLines(file).ToList<string>();

                    //    for (int j = 0; j < cmd.Count; j++)
                    //    {
                    //        if (string.IsNullOrEmpty(cmd[j]))
                    //        {
                    //            cmd.RemoveAt(j);
                    //        }
                    //    }

                    //    foreach (string s in cmd)
                    //    {
                    //        if (s.Contains("wifi down"))
                    //        {
                    //            if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                    //            {
                    //                telnet.SendAndCheck("\x3", ats.ListItems[i].Spec, ref received, 5);
                    //                if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                    //                {
                    //                    AddLog("Send " + s + " FAIL !");
                    //                    return false;
                    //                }
                    //            }
                    //        }
                    //        else if (s.Contains("grep -w ecm"))
                    //        {
                    //            if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //            {
                    //                AddLog("Send " + s + " FAIL !");
                    //                return false;
                    //            }
                    //            if (!received.Contains("bonding") || !received.Contains("vxlan"))
                    //            {
                    //                if (!telnet.SendAndCheck("/etc/init.d/qca-nss-ecm start", ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //                {
                    //                    AddLog("Send " + s + " FAIL !");
                    //                    return false;
                    //                }
                    //            }
                    //            if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //            {
                    //                AddLog("Send " + s + " FAIL !");
                    //                return false;
                    //            }
                    //            if (!received.Contains("bonding") || !received.Contains("vxlan"))
                    //            {
                    //                AddLog("Start ecm fail.");
                    //                return false;
                    //            }
                    //        }
                    //        else
                    //        {
                    //            if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //            {
                    //                AddLog("Send " + s + " FAIL !");
                    //                return false;
                    //            }
                    //        }
                    //    }

                    //    //spruce check
                    //    received = "";
                    //    if (!telnet.SendAndCheck(ats.ListItems[i].Command1, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //    {
                    //        AddLog("Send " + ats.ListItems[i].Command1 + " FAIL !");
                    //        return false;
                    //    }
                    //    AddLog(received);

                    //    string detail = telnet.getMiddleString(received, ats.ListItems[i].Command1, ats.ListItems[i].Spec).Trim();
                    //    string[] items = detail.Split('\n');
                    //    string[] match = ats.ListItems[i].CUT2.Trim().Split(',');

                    //    for (int j = 0; j < match.Length; j++)
                    //    {
                    //        if (!items[j].Contains(match[j]))
                    //        {
                    //            AddLog("spruce check Fail.");
                    //            return false;
                    //        }
                    //    }

                    //    //Run script
                    //    ats.IQLog.Clear();
                    //    ats.IQFailKey = "";
                    //    ats.IQEndItem = "";
                    //    IQ_Path = "";
                    //    string IQ_File = "";
                    //    string IQ_Plan = "";
                    //    received = "";
                    //    log_all = "";
                    //    log_output = "";
                    //    string log_current = "";
                    //    string log_cali = "";
                    //    string log_cali_rx = "";
                    //    error = "";
                    //    log = "";
                    //    type = ats.ListItems[i].Diag_CMD;
                    //    string[] binFile = ats.ListItems[i].CUT3.Trim().Split(',');
                    //    int timeout = ats.ListItems[i].Time_Out1;
                    //    ats.IQLog.Clear();

                    //    try
                    //    {
                    //        switch (type.Trim())
                    //        {
                    //            case "BLE":
                    //                IQ_Path = ats.IQ_BLE_Path;
                    //                IQ_File = ats.IQ_BLE_File;
                    //                IQ_Plan = ats.BLE_Testplan;
                    //                break;
                    //            case "WIFI":
                    //                IQ_Path = ats.IQ_Wifi_Path;
                    //                IQ_File = ats.IQ_Wifi_File;
                    //                IQ_Plan = ats.Wifi_TestPlan;
                    //                //if (retry == 0)
                    //                //{
                    //                //    timeout = ats.ListItems[i].Time_Out1;
                    //                //}
                    //                //else
                    //                //{
                    //                //    timeout = ats.ListItems[i].Time_Out;
                    //                //}
                    //                break;
                    //        }

                    //        AddLog("IQ Path : " + IQ_Path);
                    //        AddLog("IQ File : " + IQ_File);
                    //        AddLog("IQ Plan : " + IQ_Plan);
                    //        log_all = IQ_Path + "\\Log\\Log_all.txt";
                    //        log_output = IQ_Path + "\\Log\\logOutput.txt";
                    //        log_current = IQ_Path + "\\Log\\logCurrent.txt";
                    //        log_cali = IQ_Path + "\\Log\\TXCalDataLogFile.txt";

                    //        if (!File.Exists(IQ_Path + "\\" + IQ_Plan))
                    //        {
                    //            AddLog("IQ Script ( " + IQ_Plan + " ) not exists !");
                    //            return false;
                    //        }

                    //        #region Delete Log
                    //        try
                    //        {
                    //            if (!Directory.Exists(IQ_Path + "\\Log"))
                    //            {
                    //                Directory.CreateDirectory(IQ_Path + "\\Log");
                    //            }
                    //            if (File.Exists(log_all))
                    //            {
                    //                AddLog("Deleted Log_all.txt...");
                    //                File.Delete(log_all);
                    //            }
                    //            if (File.Exists(log_output))
                    //            {
                    //                AddLog("Deleted logOutput.txt...");
                    //                File.Delete(log_output);
                    //            }

                    //            if (File.Exists(log_cali))
                    //            {
                    //                AddLog("Deleted TXCalDataLogFile.txt...");
                    //                File.Delete(log_cali);
                    //            }

                    //            foreach (string f in binFile)
                    //            {
                    //                if (File.Exists(IQ_Path + "\\" + f))
                    //                {
                    //                    AddLog("Deleted " + IQ_Path + "\\" + f + "...");
                    //                    File.Delete(IQ_Path + "\\" + f);
                    //                }
                    //            }

                    //            string[] files = Directory.GetFiles(IQ_Path + "\\Log\\");
                    //            AddLog("Delete files in " + IQ_Path + "\\Log\\");
                    //            foreach (string file_1 in files)
                    //            {
                    //                if (Path.GetExtension(file_1).Contains("iqvsa"))
                    //                {
                    //                    File.Delete(file_1);
                    //                }
                    //            }
                    //        }
                    //        catch (Exception ex)
                    //        {
                    //            AddLog("Delete Log Exception : " + ex.Message);
                    //            return false;
                    //        }

                    //        #endregion

                    //        //dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, ats.ListItems[i].Time_Out);

                    //        dos.ExecuteDOSEnvironment(IQ_Path, IQ_File, " -run " + IQ_Plan + " -EXIT", ref received, true);

                    //        #region waiting log

                    //        AddLog("Wait IQ Log .... ");
                    //        DateTime DT = DateTime.Now;

                    //        while (DT.AddSeconds(timeout) > DateTime.Now)
                    //        {
                    //            Thread.Sleep(3000);

                    //            if (File.Exists(log_output))
                    //            {
                    //                AddLog("Found Wifi AT logOutput.txt...");
                    //                FileInfo fileInfo = new FileInfo(log_output);
                    //                string checkFileSize = fileInfo.Length.ToString();
                    //                if (fileInfo.Length == 0)
                    //                {
                    //                    AddLog("==> Run Over");
                    //                    return false;
                    //                }
                    //                break;
                    //            }
                    //            else
                    //            {
                    //                if (!dos.CheckTaskProcess(IQ_File.Replace(".exe", "")))
                    //                {
                    //                    break;
                    //                }
                    //            }

                    //        }
                    //        #endregion

                    //        if (!File.Exists(log_output))
                    //        {
                    //            Thread.Sleep(2000);
                    //            if (!File.Exists(log_output))
                    //            {
                    //                AddLog("Not Found logOutput.txt...");
                    //                return false;
                    //            }
                    //            //if(type.Trim()== "WIFI" && retry == 0)
                    //            //{
                    //            //    return false;
                    //            //}
                    //        }

                    //        if (!File.Exists(log_all))
                    //        {
                    //            Thread.Sleep(2000);
                    //            if (!File.Exists(log_all))
                    //            {
                    //                AddLog("Don't have Log_all.txt...");
                    //                return false;
                    //            }
                    //        }

                    //        log = common.ParseIQLog(log_all, ref error);

                    //        if (error != "")
                    //        {
                    //            AddLog("Parse IQ Log error : " + error);
                    //            return false;
                    //        }
                    //        if (log == "")
                    //        {
                    //            AddLog("Parse IQ log again...");
                    //            log = common.ParseIQLog(log_all, ref error);
                    //            if (error != "")
                    //            {
                    //                AddLog("Parse IQ Log error : " + error);
                    //                return false;
                    //            }
                    //            if (log == "")
                    //            {
                    //                AddLog("Parse IQ Log return empty...");
                    //                return false;
                    //            }
                    //        }
                    //    }
                    //    catch (Exception ex)
                    //    {
                    //        ats.AddLog(ex.Message);
                    //        ats.AddLog(ex.StackTrace);
                    //    }
                    //    finally
                    //    {
                    //        #region backup log file & Generate IQ Log

                    //        if (string.IsNullOrEmpty(ats.testDUT.mlbsn))
                    //        {
                    //            ats.testDUT.mlbsn = "GGB21E0000000000";
                    //        }
                    //        if (!Directory.Exists(IQ_Path + "\\Log\\PASS"))
                    //        {
                    //            Directory.CreateDirectory(IQ_Path + "\\Log\\PASS");
                    //        }
                    //        if (!Directory.Exists(IQ_Path + "\\Log\\FAIL"))
                    //        {
                    //            Directory.CreateDirectory(IQ_Path + "\\Log\\FAIL");
                    //        }

                    //        string IQ_result = "";
                    //        if (File.Exists(log_all))
                    //        {
                    //            string sReadAll = log;
                    //            string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    //            if (sReadAll.Contains("*  P A S S  *"))
                    //            {
                    //                AddLog("Backup Pass Log...");
                    //                IQ_result = "PASS";
                    //            }
                    //            else if (sReadAll.Contains("*  F A I L  *"))
                    //            {
                    //                AddLog("Copy Fail Log...");
                    //                IQ_result = "FAIL";
                    //            }
                    //            else
                    //            {
                    //                AddLog("Copy Fail Log...");
                    //                IQ_result = "FAIL";
                    //            }

                    //            string log_file = "";
                    //            if (ats.retest_Xtalcal)
                    //            {
                    //                log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_XtalCal_Retest.txt";
                    //            }
                    //            else
                    //            {
                    //                log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + ".txt";
                    //            }
                    //            File.Copy(log_all, log_file, true);

                    //            if (type == "WIFI" && File.Exists(log_cali))
                    //            {
                    //                if (ats.retest_Xtalcal)
                    //                {
                    //                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_Calibration_XtalCal_Retest.txt";
                    //                }
                    //                else
                    //                {
                    //                    log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + "_Calibration.txt";
                    //                }
                    //                File.Copy(log_cali, log_file, true);
                    //                ats.Cali_Log = log_file;
                    //            }

                    //            #region Generate IQ Log
                    //            try
                    //            {
                    //                string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].ItemName + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;
                    //                if (sReadAll == "")
                    //                {
                    //                    sReadAll = File.ReadAllText(log_all);
                    //                    ats.GenerateIQLog(file_name, sReadAll, type);
                    //                }
                    //                else
                    //                {
                    //                    ats.GenerateIQLog(file_name, sReadAll, type);
                    //                }
                    //            }
                    //            catch (Exception ex)
                    //            {
                    //                AddLog("Generate IQ log file exception : " + ex.Message);
                    //            }
                    //            #endregion
                    //        }
                    //        //AddLog("Log IQ Full :" + IQlog_full);

                    //        #endregion

                    //        dos.TerminateProcess();
                    //        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                    //        dos.KillTaskProcess("cmd");
                    //    }

                    //    //Parse IQ log
                    //    ats.IQLog.Clear();
                    //    ats.ListItems[i].TestValue = "FAIL";
                    //    IQ_Path = "";
                    //    //string IQ_Path = "D:";
                    //    type = ats.ListItems[i].Diag_CMD;
                    //    switch (type.Trim())
                    //    {
                    //        case "BLE":
                    //            IQ_Path = ats.IQ_BLE_Path;
                    //            break;
                    //        case "WIFI":
                    //            IQ_Path = ats.IQ_Wifi_Path;
                    //            break;
                    //    }

                    //    log_all = IQ_Path + "\\Log\\Log_all.txt";
                    //    log_output = IQ_Path + "\\Log\\logOutput.txt";

                    //    error = "";
                    //    string log2 = common.ParseIQLog(log_all, ref error);

                    //    if (error != "")
                    //    {
                    //        AddLog("Parse IQ Log error : " + error);
                    //        return false;
                    //    }
                    //    if (ats.IQFailKey != "")
                    //    {
                    //        if (ats.IQFailKey.Contains("CONNECT_IQ_TESTER") || ats.IQFailKey.Contains("INSERT_DUT") || ats.IQFailKey.Contains("INITIALIZE_DUT") || ats.IQFailKey.Contains("LOAD_PATH_LOSS_TABLE") || ats.IQFailKey.Contains("SET_INSTANCE") || ats.IQFailKey.Contains("SET_PHY_ID") || ats.IQFailKey.Contains("XTAL_CALIBRATION"))
                    //        {
                    //            AddLog("IQ Log Failed Item : " + ats.IQFailKey);
                    //            string error_des = ats.IQFailKey.Substring(ats.IQFailKey.IndexOf(".") + 1).Trim();
                    //            ats.SetErrorCode(error_des);
                    //            return false;
                    //        }
                    //        if (ats.IQFailKey.Contains("MCS1 EHT_MU"))
                    //        {
                    //            AddLog("IQ Log Failed Item : " + ats.IQFailKey);
                    //            string error_des = "wifi_tx_verify_f5975_bw20_mcs1_a1";
                    //            ats.SetErrorCode(error_des);
                    //            return false;
                    //        }
                    //    }
                    //}
                    #endregion
                    if (ats.IQFailKey.Contains("MCS1 EHT_MU"))
                    {
                        AddLog("IQ Log Failed Item : " + ats.IQFailKey);
                        string error_des = "wifi_tx_verify_f5975_bw20_mcs1_a1";
                        ats.SetErrorCode(error_des);
                        return false;
                    }
                    if (ats.IQFailKey.Contains("TX_VERIFY CALI"))
                    {
                        AddLog("IQ Log Failed Item : " + ats.IQFailKey);
                        string error_des = ats.IQFailKey.Substring(ats.IQFailKey.IndexOf(".") + 1).Trim().Replace(" ","_").ToLower();
                        ats.SetErrorCode(error_des);
                        return false;
                    }
                }
                ats.ListItems[i].TestValue = "PASS";
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }
            return false;
        }
        public bool ParseIQLog_RealTime(int i, int retry)
        {
            ats.IQLog.Clear();
            ats.ListItems[i].TestValue = "FAIL";
            string IQ_Path = "";
            string IQ_File = "";
            //string IQ_Path = "D:";
            string type = ats.ListItems[i].Diag_CMD;
            string error = "";
            string log = "";
            string log_all = "";
            string log_output = "";
            string received = "";

            try
            {
                switch (type.Trim())
                {
                    case "BLE":
                        IQ_Path = ats.IQ_BLE_Path;
                        IQ_File = ats.IQ_BLE_File;
                        break;
                    case "WIFI":
                        IQ_Path = ats.IQ_Wifi_Path;
                        IQ_File = ats.IQ_Wifi_File;
                        break;
                }

                log_all = IQ_Path + "\\Log\\Log_all.txt";
                log_output = IQ_Path + "\\Log\\logOutput.txt";

                // Send 5G 5805 he20 22dBm jamming
                //List<string> jamming_name = new List<string>() { ats.ListItems[i].CUT1 , ats.ListItems[i].CUT2 , ats.ListItems[i].CUT3 };

                if (ats.ListItems[i].CUT0 == "1")
                {
                    if (common.checkIQRun2(log_all, ats.ListItems[i].CUT1, ats.ListItems[i].Time_Out1))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                        {
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                            {
                                AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                return false;
                            }
                        }
                        if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                        {
                            AddLog("Send " + ats.ListItems[i].Diag_CMD1 + " FAIL !");
                            return false;
                        }
                    }
                    else
                    {
                        AddLog("No see key :" + ats.ListItems[i].CUT1);
                        return false;
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT2.Trim()))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT2, ats.ListItems[i].Time_Out1))
                        {
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }

                            if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD2, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                            {
                                AddLog("Send " + ats.ListItems[i].Diag_CMD2 + " FAIL !");
                                return false;
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT2);
                            return false;
                        }
                    }
                    if (!string.IsNullOrEmpty(ats.ListItems[i].CUT3.Trim()))
                    {
                        if (common.checkIQRun2(log_all, ats.ListItems[i].CUT3, ats.ListItems[i].Time_Out1))
                        {
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                            {
                                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                                {
                                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                    return false;
                                }
                            }

                            if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD3, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                            {
                                AddLog("Send " + ats.ListItems[i].Diag_CMD3 + " FAIL !");
                                return false;
                            }
                        }
                        else
                        {
                            AddLog("No see key :" + ats.ListItems[i].CUT3);
                            return false;
                        }
                    }
                    //string result = "";

                    //string key = common.checkIQRun3(log_all, ats.ListItems[i].CUT1, ats.ListItems[i].CUT2, ats.ListItems[i].CUT3, ats.ListItems[i].Time_Out1);
                    //if (key == ats.ListItems[i].CUT1)
                    //{
                    //    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    //    {
                    //        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    //        {
                    //            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    //            return false;
                    //        }
                    //    }

                    //    if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                    //    {
                    //        AddLog("Send " + ats.ListItems[i].Diag_CMD1 + " FAIL !");
                    //        return false;
                    //    }
                    //}
                    //if (key == ats.ListItems[i].CUT2)
                    //{
                    //    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    //    {
                    //        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    //        {
                    //            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    //            return false;
                    //        }
                    //    }

                    //    if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD2, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                    //    {
                    //        AddLog("Send " + ats.ListItems[i].Diag_CMD2 + " FAIL !");
                    //        return false;
                    //    }
                    //}
                    //if (key == ats.ListItems[i].CUT3)
                    //{
                    //    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    //    {
                    //        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    //        {
                    //            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    //            return false;
                    //        }
                    //    }

                    //    if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD3, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                    //    {
                    //        AddLog("Send " + ats.ListItems[i].Diag_CMD3 + " FAIL !");
                    //        return false;
                    //    }
                    //}
                    //if (key == "FAIL")
                    //{
                    //    AddLog("No see Jamming Key");
                    //    return false;
                    //}
                    //result += key + ",";
                    //key = "";
                    //if (!string.IsNullOrEmpty(ats.ListItems[i].CUT1.Trim()) || !string.IsNullOrEmpty(ats.ListItems[i].CUT2.Trim()) || !string.IsNullOrEmpty(ats.ListItems[i].CUT3.Trim()))
                    //{
                    //    if (!result.Contains(ats.ListItems[i].CUT1.Trim()) || !result.Contains(ats.ListItems[i].CUT2.Trim()) || !result.Contains(ats.ListItems[i].CUT3.Trim()))
                    //    {
                    //        key = common.checkIQRun3(log_all, ats.ListItems[i].CUT1, ats.ListItems[i].CUT2, ats.ListItems[i].CUT3, ats.ListItems[i].Time_Out1);
                    //        if (key == ats.ListItems[i].CUT1)
                    //        {
                    //            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    //            {
                    //                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    //                {
                    //                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    //                    return false;
                    //                }
                    //            }

                    //            if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                    //            {
                    //                AddLog("Send " + ats.ListItems[i].Diag_CMD1 + " FAIL !");
                    //                return false;
                    //            }
                    //        }
                    //        if (key == ats.ListItems[i].CUT2)
                    //        {
                    //            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    //            {
                    //                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    //                {
                    //                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    //                    return false;
                    //                }
                    //            }

                    //            if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD2, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                    //            {
                    //                AddLog("Send " + ats.ListItems[i].Diag_CMD2 + " FAIL !");
                    //                return false;
                    //            }
                    //        }
                    //        if (key == ats.ListItems[i].CUT3)
                    //        {
                    //            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    //            {
                    //                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    //                {
                    //                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    //                    return false;
                    //                }
                    //            }

                    //            if (!telnet.SendAndCheck(ats.ListItems[i].Diag_CMD3, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out1))
                    //            {
                    //                AddLog("Send " + ats.ListItems[i].Diag_CMD3 + " FAIL !");
                    //                return false;
                    //            }
                    //        }
                    //        if (key == "FAIL")
                    //        {
                    //            AddLog("No see Jamming Key");
                    //            return false;
                    //        }
                    //        result += key + ",";
                    //        key = "";
                    //    }
                    //}
                }
                #region waiting log

                AddLog("Wait logOutput.txt .... ");
                DateTime DT = DateTime.Now;
                while (DT.AddSeconds(ats.ListItems[i].Time_Out) > DateTime.Now)
                {

                    Thread.Sleep(3000);
                    if (File.Exists(log_output))
                    {
                        AddLog("Found Wifi AT logOutput.txt...");
                        FileInfo fileInfo = new FileInfo(log_all);
                        string checkFileSize = fileInfo.Length.ToString();
                        if (fileInfo.Length == 0)
                        {
                            AddLog("==> No data in Log_all.txt");
                            return false;
                        }
                        break;
                    }
                    else
                    {
                        if (!dos.CheckTaskProcess(IQ_File.Replace(".exe", "")))
                        {
                            break;
                        }
                    }
                }

                #endregion


                if (!File.Exists(log_output))
                {
                    AddLog("Not Found logOutput.txt...");
                    //return false;
                }

                if (!File.Exists(log_all))
                {
                    AddLog("Don't have Log_all.txt...");
                    return false;
                }

                log = common.ParseIQLog(log_all, ref error);

                if (error != "")
                {
                    AddLog("Parse IQ Log error : " + error);
                    AddLog("Try Parse log again.");
                    dos.KillTaskProcess("notepad");
                    Thread.Sleep(1000);
                    log = common.ParseIQLog(log_all, ref error);
                    if (error != "")
                    {
                        AddLog("Parse IQ Log error : " + error);
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                #region backup log file & Generate IQ Log

                if (!Directory.Exists(IQ_Path + "\\Log\\PASS"))
                {
                    Directory.CreateDirectory(IQ_Path + "\\Log\\PASS");
                }
                if (!Directory.Exists(IQ_Path + "\\Log\\FAIL"))
                {
                    Directory.CreateDirectory(IQ_Path + "\\Log\\FAIL");
                }

                string IQ_result = "";
                if (File.Exists(log_all))
                {
                    string sReadAll = log;
                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");
                    if (sReadAll.Contains("*  P A S S  *"))
                    {
                        AddLog("Backup Pass Log...");
                        IQ_result = "PASS";
                    }
                    else if (sReadAll.Contains("*  F A I L  *"))
                    {
                        AddLog("Copy Fail Log...");
                        IQ_result = "FAIL";
                    }
                    else
                    {
                        AddLog("IQ Time out...");
                        AddLog("Copy Fail Log...");
                        IQ_result = "FAIL";
                    }

                    string log_file = IQ_Path + "\\Log\\" + IQ_result + "\\" + ats.testDUT.mlbsn + "_" + sTime + "_" + ats.testmode.ToString() + "_" + IQ_result + ".txt";

                    File.Copy(log_all, log_file, true);

                    #region Generate IQ Log
                    try
                    {
                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].ItemName + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;
                        ats.GenerateIQLog(file_name, sReadAll, type);
                    }
                    catch (Exception ex)
                    {
                        AddLog("Generate IQ log file exception : " + ex.Message);
                    }
                    #endregion
                }

                #endregion

                dos.TerminateProcess();
                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                dos.KillTaskProcess("cmd");
                dos.KillTaskProcess("Control_RFSwitch");
            }

            return false;
        }

        public bool CheckIQInfo(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "";
                string keyword = ats.ListItems[i].Diag_CMD.Trim();
                string type = ats.ListItems[i].Diag_CMD1.Trim();
                if (!ats.IQLog.ContainsKey(ats.ListItems[i].CUT0))
                {
                    AddLog("Don't have key \"" + ats.ListItems[i].CUT0 + "\"");
                    return false;
                }

                string line = ats.IQLog[ats.ListItems[i].CUT0].Find(x => x.StartsWith(keyword));
                if (string.IsNullOrEmpty(line))
                {
                    AddLog("Could not find " + keyword);
                    return false;
                }

                string value = line.Substring(keyword.Length).Trim();
                string spec = "";

                AddLog("Get Value : " + value);
                ats.ListItems[i].TestValue = value;

                //switch (type)
                //{
                //    case "SN":
                //        spec = ats.IQ_SN;
                //        break;
                //    case "Model":
                //        spec = ats.IQ_model;
                //        break;
                //}

                //AddLog("Spec : " + spec);

                //if (value != spec)
                //{
                //    AddLog("Check Info FAIL !!!");
                //    return false;
                //}

                AddLog("Check Info PASS .");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool GetIQItemResult(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                string key = ats.ListItems[i].Diag_CMD.Trim();
                string item = ats.ListItems[i].Diag_CMD1.Trim();
                if (!ats.IQLog.ContainsKey(key))
                {
                    AddLog("Don't have key \"" + key + "\"");
                    return false;
                }
                if (key.Contains("SWEEP"))
                {
                    string line = ats.IQLog[key].Find(x => x.StartsWith(item));
                    if (string.IsNullOrEmpty(line))
                    {
                        AddLog("Could not find " + item);
                        return false;
                    }
                    AddLog(line);
                    double value = double.Parse(telnet.getMiddleString(line, ":", ats.ListItems[i].CUT0).Trim(), CultureInfo.InvariantCulture);
                    ats.ListItems[i].TestValue = value.ToString();

                    if (line.Contains(ats.ListItems[i].Spec))
                    {
                        return false;
                    }
                }
                else
                {
                    string line = ats.IQLog[key].Find(x => x.StartsWith(item));
                    if (string.IsNullOrEmpty(line))
                    {
                        AddLog("Could not find " + item);
                        return false;
                    }
                    AddLog(line);
                    double value = double.Parse(telnet.getMiddleString(line, ":", ats.ListItems[i].CUT0).Trim(), CultureInfo.InvariantCulture);
                    ats.ListItems[i].TestValue = value.ToString();

                    double IQ_ll = double.Parse(telnet.getMiddleString(line, "(", ",").Trim(), CultureInfo.InvariantCulture);
                    double IQ_ul = double.Parse(telnet.getMiddleString(line, ",", ")").Trim(), CultureInfo.InvariantCulture);
                    string limit_ll = ats.limits.limits[ats.ListItems[i].ItemName].lower_limit.Trim();
                    string limit_ul = ats.limits.limits[ats.ListItems[i].ItemName].upper_limit.Trim();
                    if (IQ_ll.ToString() != limit_ll || IQ_ul.ToString() != limit_ul)
                    {
                        AddLog("IQ Spec diffrent Limit !");
                        return false;
                    }

                    if (value < IQ_ll || value > IQ_ul)
                    {
                        return false;
                    }

                    if (line.Contains(ats.ListItems[i].Spec))
                    {
                        return false;
                    }
                }

                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool CheckIQLog(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";

                if (ats.IQFailKey != "")
                {
                    AddLog("IQ Log Failed Item : " + ats.IQFailKey);
                    string key = ats.IQFailKey.Trim();
                    if (!string.IsNullOrEmpty(ats.ListItems[i].Diag_CMD) && key.Contains(ats.ListItems[i].Diag_CMD))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string mcs = telnet.getMiddleString(key, "MCS", " ").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        List<string> details = ats.IQLog[key];
                        string[] spec_item = ats.ListItems[i].CUT0.Trim().Split(',');
                        string[] units = ats.ListItems[i].CUT1.Trim().Split(',');
                        string spec_fail = ats.ListItems[i].Spec;

                        foreach (string line in details)
                        {
                            for (int j = 0; j < spec_item.Length; j++)
                            {
                                if (line.StartsWith(spec_item[j]) && line.Contains(spec_fail))
                                {
                                    AddLog(line);
                                    string json_name = spec_item[j] + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_A" + ant;
                                    string error_des = json_name.ToLower();
                                    ats.SetErrorCode(error_des);
                                    return false;
                                }
                            }
                        }
                    }
                    else if (!string.IsNullOrEmpty(ats.ListItems[i].Diag_CMD1) && key.Contains(ats.ListItems[i].Diag_CMD1))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string error_des = ats.ListItems[i].Diag_CMD1.Replace(" ", "_") + "_F" + frequency + "_BW" + bw + "_A" + ant;
                        ats.SetErrorCode(error_des);
                        return false;
                    }
                    else
                    {
                        List<string> details = ats.IQLog[key];
                        foreach (string line in details)
                        {
                            if (line.Contains(ats.ListItems[i].Spec))
                            {
                                AddLog(line);
                                string error_des = key.Substring(key.IndexOf(".") + 1).Replace(" ", "_");
                                ats.SetErrorCode(error_des);
                                return false;
                            }
                        }
                    }

                    return false;
                }
                else if (!ats.IQLog.ContainsKey("SUMMARY") && ats.IQEndItem != "")
                {
                    string key = ats.IQEndItem.Trim();
                    AddLog("IQ Log End Item : " + ats.IQEndItem);
                    string error_des = key.Substring(key.IndexOf(".") + 1).Replace(" ", "_");
                    ats.SetErrorCode(error_des);
                    return false;
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool Delete_CaliData(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                string received = "";

                if (ats.IQFailKey != "" && ats.testmode == TestMode.Production)
                {
                    if (!telnet.IsTelnetConnect())
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                        {
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                            {
                                AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                return false;
                            }
                        }
                    }
                    AddLog("Telnet DUT PASS");
                    if (!telnet.SendAndCheck("dd if=/dev/zero of=/dev/mtdblock13", "root@eero-test:/#", ref received, 10))
                    {
                        AddLog("Send command false");
                        return false;
                    }
                }
                else if (!ats.IQLog.ContainsKey("SUMMARY") && ats.IQEndItem != "" && ats.testmode == TestMode.Production)
                {
                    if (!telnet.IsTelnetConnect())
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                        {
                            if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                            {
                                AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                                return false;
                            }
                        }
                    }
                    AddLog("Telnet DUT PASS");
                    if (!telnet.SendAndCheck("dd if=/dev/zero of=/dev/mtdblock13", "root@eero-test:/#", ref received, 10))
                    {
                        AddLog("Send command false");
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }
        public bool CheckIQLog_SRF(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";

                if (ats.IQFailKey != "")
                {
                    AddLog("IQ Log Failed Item : " + ats.IQFailKey);
                    string key = ats.IQFailKey.Trim();
                    if (!string.IsNullOrEmpty(ats.ListItems[i].Diag_CMD) && key.Contains(ats.ListItems[i].Diag_CMD))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string mcs = telnet.getMiddleString(key, "MCS", " ").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        List<string> details = ats.IQLog[key];
                        string spec_item = ats.ListItems[i].CUT0.Trim();
                        string[] units = ats.ListItems[i].CUT1.Trim().Split(',');
                        string spec_fail = ats.ListItems[i].Spec;

                        foreach (string line in details)
                        {
                            if (line.Contains(spec_fail))
                            {
                                AddLog(line);
                                string json_name = spec_item + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_A" + ant;
                                string error_des = json_name.ToLower();
                                ats.SetErrorCode(error_des);
                                return false;
                            }
                        }
                    }
                    else if (!string.IsNullOrEmpty(ats.ListItems[i].Diag_CMD1) && key.Contains(ats.ListItems[i].Diag_CMD1))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string error_des = ats.ListItems[i].Diag_CMD1.Replace(" ", "_") + "_F" + frequency + "_BW" + bw + "_A" + ant;
                        ats.SetErrorCode(error_des);
                        return false;
                    }
                    else
                    {
                        List<string> details = ats.IQLog[key];
                        foreach (string line in details)
                        {
                            if (line.Contains(ats.ListItems[i].Spec))
                            {
                                AddLog(line);
                                string error_des = key.Substring(key.IndexOf(".") + 1).Replace(" ", "_");
                                ats.SetErrorCode(error_des);
                                return false;
                            }
                        }
                    }

                    return false;
                }
                else if (!ats.IQLog.ContainsKey("SUMMARY") && ats.IQEndItem != "")
                {
                    string key = ats.IQEndItem.Trim();
                    AddLog("IQ Log End Item : " + ats.IQEndItem);
                    string error_des = key.Substring(key.IndexOf(".") + 1).Replace(" ", "_");
                    ats.SetErrorCode(error_des);
                    return false;
                }


                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool CheckIQKey(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(ats.ListItems[i].CUT1) && !key.Contains("[Skipped]") && key.Contains("[Failed]"))
                        {
                            AddLog(key);
                            return false;
                        }
                    }
                }
                else
                {
                    return false;
                }
                ats.ListItems[i].TestValue = "PASS";
                return true;
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }
            return false;
        }

        public bool CheckIQKey_RealTime(int i, int retry)
        {
            try
            {
                string IQ_Path = "";
                string type = ats.ListItems[i].Diag_CMD;
                switch (type.Trim())
                {
                    case "BLE":
                        IQ_Path = ats.IQ_BLE_Path;
                        break;
                    case "WIFI":
                        IQ_Path = ats.IQ_Wifi_Path;
                        break;
                }

                string log = IQ_Path + "\\log.txt";

                if (!common.checkIQRun(log, ats.ListItems[i].CUT0, ats.ListItems[i].Time_Out))
                {
                    return false;
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool CheckIQ_Power(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                string keyword = ats.ListItems[i].Diag_CMD;
                List<string> IQ_Key = new List<string>();

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        if (key.Contains("TEST_VERIFY TX_SWEEP") && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    foreach (string key in ats.IQLog.Keys)
                    {
                        if (key.Contains(keyword))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        if (key.Contains("TEST_VERIFY TX_SWEEP") && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }

                foreach (string key in IQ_Key)
                {
                    if (key.Contains("TX_SWEEP"))
                    {
                        if (!ats.IQLog.ContainsKey(key))
                        {
                            AddLog("ats.IQLog don't have key : " + key);
                            return false;
                        }
                        AddLog(key);
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string mcs = telnet.getMiddleString(key, "MCS", " ").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        string json_name = "";
                        json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_A" + ant;
                        json_name = json_name.ToLower();

                        AddLog("Json Name : " + json_name);

                        if (ats._PN != "Golden" && !ats.GoldenTest)
                        {
                            if (!ats.limits.limits.ContainsKey(json_name))
                            {
                                AddLog("Limits don't have " + json_name);
                                continue;
                            }
                        }

                        List<string> details = ats.IQLog[key];
                        
                        foreach (string line in details)
                        {
                            if (line.Contains("Skipped"))
                            {
                                break;
                            }
                            if (line.Contains("TX_POWER_DBM_PASSED_LEVEL"))
                            {
                                string value = telnet.getMiddleString(line, ":", "dBm").Trim();
                                ats.AddToEeroAPI(json_name, true, value, i, true);
                                break;
                            }
                        }
                    }
                    else
                    {
                        if (!ats.IQLog.ContainsKey(key))
                        {
                            AddLog("ats.IQLog don't have key : " + key);
                            return false;
                        }
                        AddLog(key);
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string mcs = telnet.getMiddleString(key, "MCS", " ").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        string json_name = "";
                        json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_A" + ant;
                        json_name = json_name.ToLower();

                        AddLog("Json Name : " + json_name);

                        if (ats._PN != "Golden" && !ats.GoldenTest)
                        {
                            if (!ats.limits.limits.ContainsKey(json_name))
                            {
                                AddLog("Limits don't have " + json_name);
                                continue;
                            }
                        }

                        List<string> details = ats.IQLog[key];
                        string[] spec_item = ats.ListItems[i].CUT0.Trim().Split(',');
                        string[] units = ats.ListItems[i].CUT1.Trim().Split(',');
                        string spec_fail = ats.ListItems[i].Spec;
                        bool item_error = false;
                        foreach (string lines in details)
                        {
                            if (lines.Contains("Skipped"))
                            {
                                break;
                            }
                            for (int k = 0; k < spec_item.Length; k++)
                            {
                                if (lines.StartsWith(spec_item[k]))
                                {
                                    item_error = true;
                                    break;
                                }
                            }
                            if (item_error)
                            {
                                break;
                            }
                        }
                        if (!item_error)
                        {
                            ats.AddToEeroAPI(json_name, false, "ERROR", i, true);
                            return false;
                        }
                        foreach (string line in details)
                        {
                            if (line.Contains("Skipped"))
                            {
                                break;
                            }
                            for (int j = 0; j < spec_item.Length; j++)
                            {
                                if (line.StartsWith(spec_item[j]))
                                {
                                    AddLog(line);
                                    string value = telnet.getMiddleString(line, ":", units[j]);
                                    string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                    string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                    if (line.Contains(spec_fail))
                                    {
                                        ats.AddToEeroAPI(json_name, false, value, i, true);
                                        return false;
                                    }

                                    if (ats._PN != "Golden" && !ats.GoldenTest)
                                    {
                                        if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                        {
                                            AddLog("IQ lower spec different Limit lower spec !");
                                            ats.AddToEeroAPI(json_name, false, value, i, true);
                                            return false;
                                        }

                                        if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                        {
                                            AddLog("IQ upper spec different Limit upper spec !");
                                            ats.AddToEeroAPI(json_name, false, value, i, true);
                                            return false;
                                        }
                                    }

                                    ats.AddToEeroAPI(json_name, true, value, i, true);
                                }
                            }
                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }
        public bool CheckIQ_EVM(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                string keyword = ats.ListItems[i].Diag_CMD;
                List<string> IQ_Key = new List<string>();

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    foreach (string key in ats.IQLog.Keys)
                    {
                        if (key.Contains(keyword))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }
                    AddLog(key);
                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                    string mcs = telnet.getMiddleString(key, "MCS", " ").Trim();
                    string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                    string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                    string json_name = "";
                    if (key.Contains("8DBM"))
                    {
                        json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_8DBM_A" + ant;
                    }
                    else
                    {
                        json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_A" + ant;
                    }
                    //string json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_A" + ant;
                    json_name = json_name.ToLower();

                    AddLog("Json Name : " + json_name);

                    if (!ats.limits.limits.ContainsKey(json_name))
                    {
                        AddLog("Limits don't have " + json_name);
                        continue;
                    }

                    List<string> details = ats.IQLog[key];
                    string[] spec_item = ats.ListItems[i].CUT0.Trim().Split(',');
                    string[] units = ats.ListItems[i].CUT1.Trim().Split(',');
                    string spec_fail = ats.ListItems[i].Spec;
                    bool item_error = false;
                    foreach (string lines in details)
                    {
                        if (lines.Contains("Skipped"))
                        {
                            break;
                        }
                        for (int k = 0; k < spec_item.Length; k++)
                        {
                            if (lines.StartsWith(spec_item[k]))
                            {
                                item_error = true;
                                break;
                            }
                        }
                        if (item_error)
                        {
                            break;
                        }
                    }
                    if (!item_error)
                    {
                        ats.AddToEeroAPI(json_name, false, "ERROR", i, true);
                        return false;
                    }
                    foreach (string line in details)
                    {
                        if (line.Contains("Skipped"))
                        {
                            break;
                        }
                        for (int j = 0; j < spec_item.Length; j++)
                        {
                            if (line.StartsWith(spec_item[j]))
                            {
                                AddLog(line);
                                string value = telnet.getMiddleString(line, ":", units[j]);
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                ats.AddToEeroAPI(json_name, true, value, i, true);
                            }
                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }
        public bool CheckIQ_PER(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                string keyword = ats.ListItems[i].Diag_CMD;
                List<string> IQ_Key = new List<string>();

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        if (key.Contains("TEST_VERIFY 2G JAM PER") && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        if (key.Contains("TEST_VERIFY 5G JAM PER") && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        if (key.Contains("TEST_VERIFY DDR JAMMING PER") && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    foreach (string key in ats.IQLog.Keys)
                    {
                        if (key.Contains(keyword) || key.Contains("TEST_VERIFY JAMMING PER"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }

                    AddLog(key);

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;

                    if (key.Contains("TEST_VERIFY 2G JAM PER"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string rxPer = "";
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        foreach (string line in details)
                        {
                            if (line.Contains("Skipped"))
                            {
                                break;
                            }
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                AddLog(line);
                                rxPer = telnet.getMiddleString(line, ":", "dBm").Trim();

                                json_name = "2GJAM_" + ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_P" + rxPer + "_A" + ant;

                                json_name = json_name.ToLower();

                                AddLog("Json Name : " + json_name);

                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                string value = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                ats.AddToEeroAPI(json_name, true, value, i, true);
                            }
                        }
                    }
                    else if (key.Contains("TEST_VERIFY 5G JAM PER"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string rxPer = "";
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        foreach (string line in details)
                        {
                            if (line.Contains("Skipped"))
                            {
                                break;
                            }
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                AddLog(line);
                                rxPer = telnet.getMiddleString(line, ":", "dBm").Trim();

                                json_name = "5GJAM_" + ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_P" + rxPer + "_A" + ant;

                                json_name = json_name.ToLower();

                                AddLog("Json Name : " + json_name);

                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                string value = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                ats.AddToEeroAPI(json_name, true, value, i, true);
                            }
                        }
                    }
                    else if (key.Contains("TEST_VERIFY DDR JAMMING PER"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string rxPer = "";
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        foreach (string line in details)
                        {
                            if (line.Contains("Skipped"))
                            {
                                break;
                            }
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                AddLog(line);
                                rxPer = telnet.getMiddleString(line, ":", "dBm").Trim();

                                json_name = "DDJAM_" + ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_P" + rxPer + "_A" + ant;

                                json_name = json_name.ToLower();

                                AddLog("Json Name : " + json_name);

                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                string value = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                ats.AddToEeroAPI(json_name, true, value, i, true);
                            }
                        }
                    }
                    else
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string rxPer = "";
                        string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        bool isEht = false;
                        if (key.Contains(ats.ListItems[i].Diag_CMD2))
                        {
                            isEht = true;
                        }

                        foreach (string line in details)
                        {
                            if (line.Contains("Skipped"))
                            {
                                break;
                            }
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                AddLog(line);
                                rxPer = telnet.getMiddleString(line, ":", "dBm").Trim();
                                if (isEht)
                                {
                                    json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_EHT" + bw + "_P" + rxPer + "_A" + ant;
                                }
                                else
                                {
                                    json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_P" + rxPer + "_A" + ant;
                                }

                                json_name = json_name.ToLower();

                                AddLog("Json Name : " + json_name);

                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                string value = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, value, i, true);
                                    return false;
                                }

                                ats.AddToEeroAPI(json_name, true, value, i, true);
                            }
                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool CheckIQ_PER_SWEEP(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                string keyword = ats.ListItems[i].Diag_CMD;
                List<string> IQ_Key = new List<string>();

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    #region
                    //string api_name = ats.IQEndItem;
                    //if (ats.IQEndItem.Contains("TEST_VERIFY"))
                    //{
                    //    string frequency = common.GetStringByRegex(ats.IQEndItem, @"\s\d{4}\s");
                    //    string mcs = telnet.getMiddleString(ats.IQEndItem, "MCS", " ");
                    //    string bw = telnet.getMiddleString(ats.IQEndItem, "BW-", " ");
                    //    string ant = ats.IQEndItem.Substring(ats.IQEndItem.IndexOf("ANT") + 3).Trim();

                    //    if (ats.IQEndItem.Contains(" PER "))
                    //    {

                    //        api_name = "WIFI_RX_PER_F" + frequency + "_BW" + bw + "_" + mcs;
                    //        api_name = api_name.ToLower();
                    //        foreach (string key in ats.limits.limits.Keys)
                    //        {
                    //            if (key.Contains(api_name) && key.Contains("_A" + ant))
                    //            {
                    //                api_name = key;
                    //            }
                    //        }

                    //    }
                    //    else if (ats.IQEndItem.Contains(" EVM POWER "))
                    //    {
                    //        api_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_MCS" + mcs + "_A" + ant;
                    //    }
                    //}

                    //ats.AddToEeroAPI(api_name, false, "-1", i);
                    #endregion
                    return false;
                }
                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }

                    AddLog(key);

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                    string rxPer = "";
                    string bw = telnet.getMiddleString(key, "BW-", " ").Trim();
                    string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                    string json_name = "";

                    json_name = ats.ListItems[i].Diag_CMD1 + "_F" + frequency + "_BW" + bw + "_A" + ant;

                    json_name = json_name.ToLower();

                    AddLog("Json Name : " + json_name);

                    if (!ats.limits.limits.ContainsKey(json_name))
                    {
                        AddLog("Limits don't have " + json_name);
                        break;
                    }

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    List<string> per_values = new List<string>();
                    bool start_read_value = false;

                    foreach (string line in details)
                    {
                        if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                        {
                            string value = line.Trim().Split(':')[1].Trim();
                            per_values.Add(value);
                            AddLog(ats.ListItems[i].CUT0.Trim() + " : \r\n" + value);
                            start_read_value = true;
                            continue;
                        }
                        if (start_read_value)
                        {
                            if (line.Contains("("))
                            {
                                start_read_value = false;
                                string value = line.Trim().Split('(')[0].Trim();
                                per_values.Add(value);
                                AddLog(value);
                                break;
                            }
                            else
                            {
                                string value = line.Trim();
                                per_values.Add(value);
                                AddLog(value);
                            }
                        }
                    }

                    #region
                    if (per_values.Count > 0)
                    {
                        bool rs = false;
                        for (int j = per_values.Count - 1; j >= 0; j--)
                        {
                            if (Convert.ToDouble(per_values[j]) < 10)
                            {
                                rs = true;
                                string final_value = per_values[j];
                                AddLog("Final value = " + final_value);

                                ats.AddToEeroAPI(json_name, true, final_value, i, true);
                                break;
                            }
                        }

                        if (!rs)
                        {
                            AddLog("Don't have PASS value .");
                            ats.AddToEeroAPI(json_name, false, per_values[per_values.Count - 1], i, true);
                            return false;
                        }
                    }
                    else
                    {
                        AddLog("Don't have values...");
                        ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        return false;
                    }
                    #endregion
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool CheckOfdmaPower(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                List<string> IQ_Key = new List<string>();
                List<string> ofdma_name = new List<string>();

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains("TEST_BUILD"))
                        {
                            ofdma_name.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        else if (key.Contains("TEST_RUN"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    return false;
                }

                for (int k = 0; k < IQ_Key.Count; k++)
                {
                    string key = IQ_Key[k];
                    string name = ofdma_name[k];
                    if (!ats.IQLog.ContainsKey(name))
                    {
                        AddLog("ats.IQLog don't have key : " + name);
                        return false;
                    }

                    AddLog(key);
                    string frequency = common.GetStringByRegex(name, @"\s\d{4}\s").Trim();
                    string ant = name.Substring(name.IndexOf("ANT") + 3).Trim();
                    string json_name = "";

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;

                    foreach (string line in details)
                    {

                        if (line.Contains(".EVM.") && line.Contains(ats.ListItems[i].Diag_CMD))
                        {
                            AddLog(line);
                            string[] items = line.Trim().Split('.');
                            string user = items[0].Trim();
                            string mcs = items[3].Trim();
                            json_name = ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_" + user + "_" + mcs + "_a" + ant;
                            json_name = json_name.ToLower();
                            AddLog("Json Name : " + json_name);

                            if (!ats.limits.limits.ContainsKey(json_name))
                            {
                                AddLog("Limits don't have " + json_name);
                                continue;
                            }

                            string value = telnet.getMiddleString(line, ":", "dBm").Trim();
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, value, i, true);
                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, value, i, true);
                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, value, i, true);
                                return false;
                            }

                            ats.AddToEeroAPI(json_name, true, value, i, true);
                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool CheckOfdmaEVM(int i, int retry)
        {
            try
            {
                ats.ListItems[i].TestValue = "FAIL";
                List<string> IQ_Key = new List<string>();
                List<string> ofdma_name = new List<string>();

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains("TEST_BUILD"))
                        {
                            ofdma_name.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        else if (key.Contains("TEST_RUN"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    return false;
                }

                for (int k = 0; k < IQ_Key.Count; k++)
                {
                    string key = IQ_Key[k];
                    string name = ofdma_name[k];
                    if (!ats.IQLog.ContainsKey(name))
                    {
                        AddLog("ats.IQLog don't have key : " + name);
                        return false;
                    }

                    AddLog(key);
                    string frequency = common.GetStringByRegex(name, @"\s\d{4}\s").Trim();
                    string ant = name.Substring(name.IndexOf("ANT") + 3).Trim();
                    string json_name = "";

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;

                    foreach (string line in details)
                    {

                        if (line.Contains(".EVM.") && line.Contains(ats.ListItems[i].Diag_CMD))
                        {
                            AddLog(line);
                            string[] items = line.Trim().Split('.');
                            string user = items[0].Trim();
                            string mcs = items[3].Trim();
                            json_name = ats.ListItems[i].Diag_CMD1 + "_f" + frequency.Trim() + "_" + user + "_" + mcs + "_a" + ant;
                            json_name = json_name.ToLower();
                            AddLog("Json Name : " + json_name);

                            if (!ats.limits.limits.ContainsKey(json_name))
                            {
                                AddLog("Limits don't have " + json_name);
                                continue;
                            }

                            string value = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT0).Trim();
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, value, i, true);
                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, value, i, true);
                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, value, i, true);
                                return false;
                            }

                            ats.AddToEeroAPI(json_name, true, value, i, true);
                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool SendFileCommandToDUT(int i, int retry)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }
                

                string file = ats.ListItems[i].Command.Trim();
                if (!File.Exists(file))
                {
                    AddLog("Don't have " + file);
                    return false;
                }

                List<string> cmd = File.ReadAllLines(file).ToList<string>();

                for (int j = 0; j < cmd.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }

                foreach (string s in cmd)
                {
                    if (s.Contains("wifi down"))
                    {
                        if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                        {
                            telnet.SendAndCheck("\x3", ats.ListItems[i].Spec, ref received, 5);
                            if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                            {
                                AddLog("Send " + s + " FAIL !");
                                return false;
                            }
                        }
                    }
                    else if (s.Contains("diag_socket_app"))
                    {
                        if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 20))
                        {
                            telnet.SendAndCheck("\x3", ats.ListItems[i].Spec, ref received, 5);
                        }
                    }
                    //else if (s.Contains("network restart"))
                    //{
                    //    if (!telnet.SendAndCheck(s, "###", ref received, 2))
                    //    {
                    //        //AddLog("Send " + s + " FAIL !");
                    //        //return false;
                    //    }
                    //}
                    else if (s.Contains("wan.ifname"))
                    {
                        if (!telnet.SendAndCheck(s, "1", ref received, 5))
                        {
                            return false;
                        }
                    }
                    //else if (s.Contains("grep -w ecm"))
                    //{
                    //    if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //    {
                    //        AddLog("Send " + s + " FAIL !");
                    //        return false;
                    //    }
                    //    if (!received.Contains("bonding") || !received.Contains("vxlan"))
                    //    {
                    //        if (!telnet.SendAndCheck("/etc/init.d/qca-nss-ecm start", ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //        {
                    //            AddLog("Send " + s + " FAIL !");
                    //            return false;
                    //        }
                    //    }
                    //    if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    //    {
                    //        AddLog("Send " + s + " FAIL !");
                    //        return false;
                    //    }
                    //    if (!received.Contains("bonding") || !received.Contains("vxlan"))
                    //    {
                    //        AddLog("Start ecm fail.");
                    //        return false;
                    //    }
                    //}
                    else
                    {
                        if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                        {
                            AddLog("Send " + s + " FAIL !");
                            return false;
                        }
                    }
                }
                //string restart_cmd = @"/etc/init.d/network restart";
                //AddLog("Send: " + restart_cmd);
                //if (!telnet.SendAndCheck(restart_cmd, "#", ref received, ats.ListItems[i].Time_Out))
                //{
                //    AddLog("Send command FAIL !");
                //    return false;
                //}
                //AddLog("Send: " + restart_cmd + " OK");
                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool SendFileCommandToDUT_Ladro(int i, int retry)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                    {
                        AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                        return false;
                    }
                }

                string file = ats.ListItems[i].Command.Trim();
                if (!File.Exists(file))
                {
                    AddLog("Don't have " + file);
                    return false;
                }

                List<string> cmd = File.ReadAllLines(file).ToList<string>();

                for (int j = 0; j < cmd.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }

                foreach (string s in cmd)
                {
                    if (s.Contains("wifi down"))
                    {
                        if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                        {
                            telnet.SendAndCheck("\x3", ats.ListItems[i].Spec, ref received, 5);
                            if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                            {
                                AddLog("Send " + s + " FAIL !");
                                return false;
                            }
                        }
                    }
                    else
                    {
                        if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                        {
                            AddLog("Send " + s + " FAIL !");
                            return false;
                        }
                    }
                }
                string dhcp_check = @"uci show network | grep -ir ""network.wan.ifname"" -c";
                for (int m = 0; m <= 3; m++)
                {
                    if (m == 3)
                    {
                        AddLog("Send DHCP command FAIL !");
                        ats.ListItems[i].TestValue = "FAIL";
                        return false;
                    }
                    if (!telnet.SendAndCheck(dhcp_check, "1", ref received, ats.ListItems[i].Time_Out))
                    {
                        foreach (string s in cmd)
                        {
                            if (s.Contains("wifi down"))
                            {
                                if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                                {
                                    telnet.SendAndCheck("\x3", ats.ListItems[i].Spec, ref received, 5);
                                    if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, 15))
                                    {
                                        AddLog("Send " + s + " FAIL !");
                                        return false;
                                    }
                                }
                            }
                            else
                            {
                                if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                                {
                                    AddLog("Send " + s + " FAIL !");
                                    return false;
                                }
                            }
                        }
                        continue;
                    }
                    else
                    {
                        break;
                    }
                }

                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received, 2))
                {
                  
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }
        public bool SendFileCommandToDUT_Ladro_RTT(int i, int retry)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";

                if (!telnet.IsTelnetConnect())
                {
                    if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                    {
                        if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", "#"))
                        {
                            AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                            return false;
                        }
                    }
                }
                

                string file = ats.ListItems[i].Command.Trim();
                if (!File.Exists(file))
                {
                    AddLog("Don't have " + file);
                    return false;
                }

                List<string> cmd = File.ReadAllLines(file).ToList<string>();

                for (int j = 0; j < cmd.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }

                foreach (string s in cmd)
                {
                    if (s.Contains("network restart"))
                    {
                        if (!telnet.SendAndCheck(s, "####", ref received, 2))
                        {

                        }
                    }
                    else
                    {
                        if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                        {
                            AddLog("Send " + s + " FAIL !");
                            return false;
                        }
                    }
                }
                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet.LogoutTelnet();
            }

            return false;
        }
        public bool CheckOFDMA_EVT(int i)
        {
            try
            {
                string IQ_Path = "";
                string log_output = "";

                ats.ListItems[i].TestValue = "FAIL";

                IQ_Path = ats.IQ_Wifi_Path;
                log_output = IQ_Path + "\\Log\\logOutput.txt";
                string[] data = File.ReadAllLines(log_output);
                foreach (string line in data)
                {
                    if (string.IsNullOrEmpty(line.Trim()))
                    {
                        continue;
                    }
                    if (line.Contains(ats.ListItems[i].Diag_CMD))
                    {
                        if (line.Contains(ats.ListItems[i].Spec))
                        {
                            return false;
                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }
        public bool SendFileCommandToGolden(int i, int retry)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (ats.ListItems[i].CUT0 == "1")
                {
                    ats.ListItems[i].TestValue = "PASS";
                    return true;
                }
                if (!telnet_gd.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                string file = ats.ListItems[i].Command.Trim();
                if (!File.Exists(file))
                {
                    AddLog("Don't have " + file);
                    return false;
                }

                List<string> cmd = File.ReadAllLines(file).ToList<string>();

                for (int j = 0; j < cmd.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }

                foreach (string s in cmd)
                {
                    if (!telnet_gd.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + s + " FAIL !");
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                //telnet_gd.LogoutTelnet();
            }

            return false;
        }

        public bool WifiTestSetup(int i, int retry)
        {
            try
            {
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!telnet.SendAndCheck(ats.ListItems[i].Command, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }
                AddLog(received);

                string detail = telnet.getMiddleString(received, ats.ListItems[i].Command, ats.ListItems[i].Spec).Trim();
                string[] items = detail.Split('\n');
                string[] match = ats.ListItems[i].CUT0.Trim().Split(',');

                for (int j = 0; j < match.Length; j++)
                {
                    if (!items[j].Contains(match[j]))
                    {
                        return false;
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool LEDTest_Auto(int i, int retry)
        {
            string received = "";
            string error = "";
            ats.ListItems[i].TestValue = "FAIL";

            try
            {
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                if (!fix.Open(ats.ListItems[i].COM_Port, ats.ListItems[i].BaudRate, ref error))
                {
                    ats.AddLog("Open Fixture Fail !!!");
                    if (error != "")
                    {
                        AddLog(error);
                    }
                    return false;
                }
                ats.AddLog("Open " + ats.ListItems[i].COM_Port + " PASS !!!");

                List<string> cmd = new List<string>() { ats.ListItems[i].Diag_CMD, ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Diag_CMD2,
                ats.ListItems[i].Diag_CMD3,ats.ListItems[i].Diag_CMD4,ats.ListItems[i].Diag_CMD5,ats.ListItems[i].Diag_CMD6,
                ats.ListItems[i].Diag_CMD7,ats.ListItems[i].Diag_CMD8,ats.ListItems[i].Diag_CMD9,ats.ListItems[i].Diag_CMD10};

                for (int j = 0; j < cmd.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }

                foreach (string s in cmd)
                {
                    if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + s + " FAIL !");
                        return false;
                    }
                }

                Thread.Sleep(1000);

                fix.ReceiveDataFromRS232(ref received, ref error);
                if (!fix.SendAndCheck_fix(ats.ListItems[i].Command, "\r\n", ref received, ref error, ats.ListItems[i].Time_Out1))
                {
                    AddLog("Send command fail !!!");
                    return false;
                }

                string r = telnet.getMiddleString(received, "R=", ",").Trim();
                string g = telnet.getMiddleString(received, "G=", ",").Trim();
                string b = received.Substring(received.IndexOf("B=") + 2).Trim();

                string[] api_name = ats.ListItems[i].API_NAME.Trim().Split(',');

                #region R
                double r_value = double.Parse(r, CultureInfo.InvariantCulture);
                double r_ll = double.Parse(ats.limits.limits[api_name[0]].lower_limit, CultureInfo.InvariantCulture);
                double r_ul = double.Parse(ats.limits.limits[api_name[0]].upper_limit, CultureInfo.InvariantCulture);

                if (r_value < r_ll || r_value > r_ul)
                {
                    ats.AddToEeroAPI(api_name[0], false, r, i, true);
                    return false;
                }

                ats.AddToEeroAPI(api_name[0], true, r, i, true);

                #endregion

                #region G
                double g_value = double.Parse(g, CultureInfo.InvariantCulture);
                double g_ll = double.Parse(ats.limits.limits[api_name[1]].lower_limit, CultureInfo.InvariantCulture);
                double g_ul = double.Parse(ats.limits.limits[api_name[1]].upper_limit, CultureInfo.InvariantCulture);

                if (g_value < g_ll || g_value > g_ul)
                {
                    ats.AddToEeroAPI(api_name[1], false, g, i);
                    return false;
                }

                ats.AddToEeroAPI(api_name[1], true, g, i);

                #endregion

                #region B
                double b_value = double.Parse(b, CultureInfo.InvariantCulture);
                double b_ll = double.Parse(ats.limits.limits[api_name[2]].lower_limit, CultureInfo.InvariantCulture);
                double b_ul = double.Parse(ats.limits.limits[api_name[2]].upper_limit, CultureInfo.InvariantCulture);

                if (b_value < b_ll || b_value > b_ul)
                {
                    ats.AddToEeroAPI(api_name[2], false, b, i);
                    return false;
                }

                ats.AddToEeroAPI(api_name[2], true, b, i);

                #endregion

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                fix.Close();
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool LEDTest_Manual(int i, int retry)
        {
            string received = "";
            ats.ListItems[i].TestValue = "FAIL";
            string[] message = ats.ListItems[i].CUT0.Trim().Split(',');

            try
            {
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }

                List<string> cmd = new List<string>() { ats.ListItems[i].Diag_CMD, ats.ListItems[i].Diag_CMD1, ats.ListItems[i].Diag_CMD2,
                ats.ListItems[i].Diag_CMD3,ats.ListItems[i].Diag_CMD4,ats.ListItems[i].Diag_CMD5,ats.ListItems[i].Diag_CMD6,
                ats.ListItems[i].Diag_CMD7,ats.ListItems[i].Diag_CMD8,ats.ListItems[i].Diag_CMD9,ats.ListItems[i].Diag_CMD10};

                for (int j = 0; j < cmd.Count; j++)
                {
                    if (string.IsNullOrEmpty(cmd[j]))
                    {
                        cmd.RemoveAt(j);
                    }
                }

                foreach (string s in cmd)
                {
                    if (!telnet.SendAndCheck(s, ats.ListItems[i].Spec, ref received, ats.ListItems[i].Time_Out))
                    {
                        AddLog("Send " + s + " FAIL !");
                        return false;
                    }
                }

                if (MessageBox.Show("Đèn có sáng màu " + message[0] + " hay không ?\r\nIs the LED " + message[1], "Check LED", MessageBoxButtons.YesNo) == DialogResult.No)
                {
                    AddLog("LED Fail");
                    return false;
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool CPUTempAfterBootup(int i, int retry)
        {
            try
            {
                if (ats.testmode == TestMode.Debug)
                {
                    AddLog("Debug Mode, Skip this test .");
                    ats.ListItems[i].TestValue = "";
                    return true;
                }
                string prompt = ats.ListItems[i].Spec;
                string received = "";
                ats.ListItems[i].TestValue = "FAIL";
                if (!telnet.LoginTelnet(ats.ListItems[i].DUT_IP, "23", "", "", ats.ListItems[i].Spec))
                {
                    AddLog("Telnet to " + ats.ListItems[i].DUT_IP + " FAIL !!!");
                    return false;
                }


                if (!telnet.SendAndCheck(ats.ListItems[i].Command, prompt, ref received, ats.ListItems[i].Time_Out))
                {
                    AddLog("Send " + ats.ListItems[i].Command + " FAIL !");
                    return false;
                }
                string value = "";
                string spec = "";

                switch (ats.ListItems[i].Diag_CMD)
                {
                    case "SN":
                        value = telnet.getMiddleString(received, "serial=", prompt).Trim();
                        spec = ats.testDUT.mlbsn;
                        break;
                    case "MAC":
                        value = telnet.getMiddleString(received, "mac=", prompt).Trim().Replace(":", "").ToUpper();
                        spec = ats.testDUT.ethernetmac;
                        break;
                }


                ats.ListItems[i].TestValue = value;
                AddLog("Get Value : " + value);
                AddLog("Spec : " + spec);

                if (value != spec)
                {
                    AddLog("Check " + ats.ListItems[i].Diag_CMD + " FAIL !!!");
                    return false;
                }
                AddLog("Check " + ats.ListItems[i].Diag_CMD + " PASS.");
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                telnet.LogoutTelnet();
            }

            return false;
        }

        public bool SRF_WiFiTransmitPowerTestTx(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();
            Dictionary<string, double[]> PathLoss = new Dictionary<string, double[]>();
            string standard_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD2.Trim();
            string normal_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD3.Trim();
            string error = "";

            try
            {
                #region Delete normal pathloss
                if (File.Exists(normal_pathloss))
                {
                    try
                    {
                        File.Delete(normal_pathloss);
                    }
                    catch (Exception ex)
                    {
                        AddLog(ex.Message);
                        MessageBox.Show("Delete pathloss exception : " + ex.Message);
                        Environment.Exit(0);
                    }

                }
                #endregion

                PathLoss = common.ReadPathLoss(standard_pathloss, ref error);

                if (error != "")
                {
                    AddLog("Read PathLoss Error : " + error);
                    MessageBox.Show("Read PathLoss Error : " + error);
                    Environment.Exit(0);
                }

                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")));
                        }
                    }
                }
                else
                {
                    return false;
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s");
                    string mcs = telnet.getMiddleString(key, "MCS", " ");
                    string bw = telnet.getMiddleString(key, "BW-", " ");
                    string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                    string json_name = ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_" + mcs + "_a" + ant;

                    AddLog(json_name);

                    if (!ats.limits.limits.ContainsKey(json_name))
                    {
                        AddLog("Limits don't have " + json_name);
                        continue;
                    }

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    double value = -99;
                    double TxPower = -99;
                    double CableLoss = -99;

                    foreach (string line in details)
                    {

                        if (line.Contains("TX_POWER_DBM"))
                        {
                            string stxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                            TxPower = double.Parse(stxPower, CultureInfo.InvariantCulture);
                        }
                        if (line.Contains("CABLE_LOSS_DB_RET"))
                        {
                            string scableLoss = telnet.getMiddleString(line, ":", "dB").Trim();
                            CableLoss = double.Parse(scableLoss, CultureInfo.InvariantCulture);
                        }

                        if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                        {
                            AddLog(line);
                            string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                            value = double.Parse(svalue, CultureInfo.InvariantCulture);
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }


                        }

                        if (line.Contains(spec_fail))
                        {
                            AddLog(line);
                            ats.AddToEeroAPI(json_name, false, "-1", i, true);
                            break;
                        }

                    }

                    if (TxPower == -99 || CableLoss == -99 || value == -99)
                    {
                        ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        return false;
                    }

                    CableLoss = CableLoss - (value - TxPower);   //更新PathLoss
                    if (!PathLoss.ContainsKey(frequency))
                    {
                        AddLog(standard_pathloss + " don't have key " + frequency);
                        ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        return false;
                    }
                    int iant = Convert.ToInt32(ant) - 1;
                    double[] PathLossValue = PathLoss[frequency];
                    PathLossValue[iant] = CableLoss;

                    PathLoss[frequency] = PathLossValue;

                    ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                for (int j = 0; j < 3; j++)
                {
                    common.UpdatePathLoss(PathLoss, normal_pathloss, ref error);
                    if (File.Exists(normal_pathloss))
                    {
                        AddLog("save  " + normal_pathloss + " OK");
                        break;
                    }
                }
            }

            return false;
        }

        public bool SRF_WiFiTransmitPowerTestRx(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();

            try
            {
                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")));
                        }
                    }
                }
                else
                {
                    return false;
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s");
                    string bw = telnet.getMiddleString(key, "BW-", " ");
                    string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    string json_name = "";
                    string power = "";
                    string svalue = "";

                    foreach (string line in details)
                    {
                        if (line.StartsWith("RX_POWER_DBM"))
                        {
                            power = telnet.getMiddleString(line, ":", "dBm").Trim();

                            json_name = ats.ListItems[i].Diag_CMD1 + "_" + frequency + "_" + bw + "_p" + power + "_" + ant;

                            AddLog(json_name);

                            if (!ats.limits.limits.ContainsKey(json_name))
                            {
                                AddLog("Limits don't have " + json_name);
                                break;
                            }
                        }

                        if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                        {
                            AddLog(line);
                            svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }
                        }

                        if (line.Contains(spec_fail))
                        {
                            AddLog(line);
                            ats.AddToEeroAPI(json_name, false, "-1", i, true);
                            break;
                        }
                    }

                    ats.AddToEeroAPI(json_name, true, svalue.ToString(), i, true);
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool SRF_BluetoothTxTest(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();
            Dictionary<string, string> PathLoss = new Dictionary<string, string>();
            string pathloss_path = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD4.Trim();
            string error = "";

            try
            {
                #region Delete pathloss
                if (File.Exists(pathloss_path))
                {
                    try
                    {
                        File.Delete(pathloss_path);
                    }
                    catch (Exception ex)
                    {
                        AddLog(ex.Message);
                        MessageBox.Show("Delete pathloss exception : " + ex.Message);
                        Environment.Exit(0);
                    }

                }
                #endregion


                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")));
                        }
                    }
                }
                else
                {
                    return false;
                }

                foreach (string key in IQ_Key)
                {
                    PathLoss = new Dictionary<string, string>();
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s");

                    string json_name = ats.ListItems[i].Diag_CMD2 + "_f" + frequency;

                    AddLog(json_name);

                    if (!ats.limits.limits.ContainsKey(json_name))
                    {
                        AddLog("Limits don't have " + json_name);
                        continue;
                    }

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    double value = -99;
                    double TxPower = -99;
                    double CableLoss = -99;

                    foreach (string line in details)
                    {

                        if (line.Contains(ats.ListItems[i].CUT0.Trim()))
                        {
                            string stxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                            TxPower = double.Parse(stxPower, CultureInfo.InvariantCulture);
                        }
                        if (line.Contains(ats.ListItems[i].CUT1.Trim()))
                        {
                            string scableLoss = telnet.getMiddleString(line, ":", "dB").Trim();
                            CableLoss = double.Parse(scableLoss, CultureInfo.InvariantCulture);
                        }

                        if (line.StartsWith(ats.ListItems[i].Diag_CMD1.Trim()))
                        {
                            AddLog(line);
                            string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].Diag_CMD3.Trim());
                            value = double.Parse(svalue, CultureInfo.InvariantCulture);
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }


                        }

                        if (line.Contains(spec_fail))
                        {
                            AddLog(line);
                            ats.AddToEeroAPI(json_name, false, "-1", i, true);
                            break;
                        }

                    }

                    if (TxPower == -99 || CableLoss == -99 || value == -99)
                    {
                        ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        return false;
                    }

                    CableLoss = CableLoss - (value - TxPower);   //更新PathLoss

                    PathLoss.Add(frequency, CableLoss.ToString());

                    ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                for (int j = 0; j < 3; j++)
                {
                    common.UpdatePathLoss(PathLoss, pathloss_path, ref error);
                    if (File.Exists(pathloss_path))
                    {
                        AddLog("save  " + pathloss_path + " OK");
                        break;
                    }
                }
            }

            return false;
        }

        public bool SRF_BluetoothRxTest(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();

            try
            {
                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")));
                        }
                    }
                }
                else
                {
                    return false;
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s");
                    string json_name = "";

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    double value = -99;

                    foreach (string line in details)
                    {

                        if (line.Contains(ats.ListItems[i].CUT0.Trim()))
                        {
                            string rxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                            json_name = ats.ListItems[i].Diag_CMD2 + "_f" + frequency + "_p" + rxPower;

                            AddLog(json_name);

                            if (!ats.limits.limits.ContainsKey(json_name))
                            {
                                AddLog("Limits don't have " + json_name);
                                continue;
                            }
                        }

                        if (line.StartsWith(ats.ListItems[i].Diag_CMD1.Trim()))
                        {
                            AddLog(line);
                            string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].Diag_CMD3.Trim());
                            value = double.Parse(svalue, CultureInfo.InvariantCulture);
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                return false;
                            }


                        }

                        if (line.Contains(spec_fail))
                        {
                            AddLog(line);
                            ats.AddToEeroAPI(json_name, false, "-1", i, true);
                            break;
                        }

                    }

                    ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool SRF_WiFiTransmitPowerTestTx_RealTime(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();
            List<string> IQ_Key2 = new List<string>();
            Dictionary<string, double[]> PathLoss = new Dictionary<string, double[]>();
            string standard_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD2.Trim();
            string normal_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD3.Trim();
            string error = "";
            string IQ_File = ats.IQ_Wifi_File;

            try
            {
                #region Delete normal pathloss
                if (File.Exists(normal_pathloss))
                {
                    try
                    {
                        File.Delete(normal_pathloss);
                    }
                    catch (Exception ex)
                    {
                        AddLog(ex.Message);
                        MessageBox.Show("Delete pathloss exception : " + ex.Message);
                        Environment.Exit(0);
                    }

                }
                #endregion

                PathLoss = common.ReadPathLoss(standard_pathloss, ref error);

                if (error != "")
                {
                    AddLog("Read PathLoss Error : " + error);
                    MessageBox.Show("Kiểm tra lại file " + standard_pathloss + "\r\nGiá trị không đúng định dạng hoặc có khoảng trắng !");
                    Environment.Exit(0);
                }

                foreach (string key in ats.IQLog.Keys)
                {
                    if (key.Contains("CONNECT_IQ_TESTER") || key.Contains("INSERT_DUT") || key.Contains("INITIALIZE_DUT") || key.Contains("LOAD_PATH_LOSS_TABLE"))
                    {
                        IQ_Key2.Add(key);
                    }
                    if (key.Contains(keyword))
                    {
                        IQ_Key.Add(key);
                    }
                }

                foreach (string key in IQ_Key2)
                {
                    //AddLog("IQ_Key2: " + key);
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");
                        return false;
                    }

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;

                    string IQ_result = "FAIL";
                    string IQ_Path = ats.IQ_Wifi_Path;
                    string log_all = IQ_Path + "\\Log\\Log_all.txt";

                    foreach (string line in details)
                    {
                        //AddLog(line);
                        if (line.Contains(spec_fail))
                        {
                            AddLog(line);
                            dos.TerminateProcess();
                            dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                            dos.KillTaskProcess("cmd");
                            dos.KillTaskProcess("Control_RFSwitch");

                            if (File.Exists(log_all))
                            {
                                string sReadAll = File.ReadAllText(log_all);
                                string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                #region Generate IQ Log
                                try
                                {
                                    string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                    ats.GenerateIQLog(file_name, sReadAll, "WIFI");
                                }
                                catch (Exception ex)
                                {
                                    AddLog("Generate IQ log file exception : " + ex.Message);
                                }
                                #endregion
                            }

                            AddLog("IQ Log Failed Item : " + key);
                            string error_des = key.Substring(key.IndexOf(".") + 1).Trim();
                            ats.SetErrorCode(error_des);
                            return false;
                        }
                    }
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");
                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                    string mcs = telnet.getMiddleString(key, "MCS", " ");
                    string bw = telnet.getMiddleString(key, "BW-", " ");
                    string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                    string json_name = ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_mcs" + mcs + "_a" + ant;

                    AddLog(json_name);

                    if (!ats.limits.limits.ContainsKey(json_name))
                    {
                        AddLog("Limits don't have " + json_name);
                        continue;
                    }

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    double value = -99;
                    double TxPower = -99;
                    double CableLoss = -99;

                    string IQ_result = "FAIL";
                    string IQ_Path = ats.IQ_Wifi_Path;
                    string log_all = IQ_Path + "\\Log\\Log_all.txt";

                    foreach (string line in details)
                    {
                        //AddLog(line);
                        if (line.Contains("TX_POWER_DBM"))
                        {
                            string stxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                            TxPower = double.Parse(stxPower, CultureInfo.InvariantCulture);
                        }
                        if (line.Contains("CABLE_LOSS_DB_RET"))
                        {
                            string scableLoss = telnet.getMiddleString(line, ":", "dB").Trim();
                            CableLoss = double.Parse(scableLoss, CultureInfo.InvariantCulture);
                        }

                        if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                        {
                            AddLog(line);
                            string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                            value = double.Parse(svalue, CultureInfo.InvariantCulture);
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                dos.TerminateProcess();
                                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                                dos.KillTaskProcess("cmd");
                                dos.KillTaskProcess("Control_RFSwitch");

                                if (File.Exists(log_all))
                                {
                                    string sReadAll = File.ReadAllText(log_all);
                                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                    #region Generate IQ Log
                                    try
                                    {
                                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                        ats.GenerateIQLog(file_name, sReadAll, "WIFI");
                                    }
                                    catch (Exception ex)
                                    {
                                        AddLog("Generate IQ log file exception : " + ex.Message);
                                    }
                                    #endregion
                                }

                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                dos.TerminateProcess();
                                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                                dos.KillTaskProcess("cmd");
                                dos.KillTaskProcess("Control_RFSwitch");

                                if (File.Exists(log_all))
                                {
                                    string sReadAll = File.ReadAllText(log_all);
                                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                    #region Generate IQ Log
                                    try
                                    {
                                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                        ats.GenerateIQLog(file_name, sReadAll, "WIFI");
                                    }
                                    catch (Exception ex)
                                    {
                                        AddLog("Generate IQ log file exception : " + ex.Message);
                                    }
                                    #endregion
                                }

                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                dos.TerminateProcess();
                                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                                dos.KillTaskProcess("cmd");
                                dos.KillTaskProcess("Control_RFSwitch");

                                if (File.Exists(log_all))
                                {
                                    string sReadAll = File.ReadAllText(log_all);
                                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                    #region Generate IQ Log
                                    try
                                    {
                                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                        ats.GenerateIQLog(file_name, sReadAll, "WIFI");
                                    }
                                    catch (Exception ex)
                                    {
                                        AddLog("Generate IQ log file exception : " + ex.Message);
                                    }
                                    #endregion
                                }

                                return false;
                            }
                        }

                        if (line.Contains(spec_fail))
                        {
                            AddLog(line);
                            dos.TerminateProcess();
                            dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                            dos.KillTaskProcess("cmd");
                            dos.KillTaskProcess("Control_RFSwitch");

                            if (File.Exists(log_all))
                            {
                                string sReadAll = File.ReadAllText(log_all);
                                string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                #region Generate IQ Log
                                try
                                {
                                    string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                    ats.GenerateIQLog(file_name, sReadAll, "WIFI");
                                }
                                catch (Exception ex)
                                {
                                    AddLog("Generate IQ log file exception : " + ex.Message);
                                }
                                #endregion
                            }

                            ats.AddToEeroAPI(json_name, false, "-1", i, true);
                            return false;
                        }
                    }

                    if (TxPower == -99 || CableLoss == -99 || value == -99)
                    {
                        AddLog("Have one value is -99");
                        ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");

                        if (File.Exists(log_all))
                        {
                            string sReadAll = File.ReadAllText(log_all);
                            string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                            #region Generate IQ Log
                            try
                            {
                                string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                ats.GenerateIQLog(file_name, sReadAll, "WIFI");
                            }
                            catch (Exception ex)
                            {
                                AddLog("Generate IQ log file exception : " + ex.Message);
                            }
                            #endregion
                        }

                        return false;
                    }

                    if (!PathLoss.ContainsKey(frequency))
                    {
                        AddLog(standard_pathloss + " don't have key " + frequency);
                        ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");
                        return false;
                    }

                    int iant = Convert.ToInt32(ant);
                    double[] PathLossValue = PathLoss[frequency];
                    //AddLog("Current pathloss of " + frequency + " : " + PathLoss[frequency].GetValue.t);
                    CableLoss = PathLossValue[iant] - (value - TxPower);   //更新PathLoss
                    PathLossValue[iant] = CableLoss;

                    PathLoss[frequency] = PathLossValue;
                    //AddLog("New pathloss of " + frequency + " : " + PathLoss[frequency].ToString());

                    ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                for (int j = 0; j < 3; j++)
                {
                    common.UpdatePathLoss(PathLoss, normal_pathloss, ref error);
                    if (File.Exists(normal_pathloss))
                    {
                        AddLog("save  " + normal_pathloss + " OK");
                        break;
                    }
                }
            }
            dos.TerminateProcess();
            dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
            dos.KillTaskProcess("cmd");
            dos.KillTaskProcess("Control_RFSwitch");
            return false;
        }

        public bool SRF_WiFiTransmitPowerTestTx_RealTime_Golden(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();
            Dictionary<string, double[]> PathLoss = new Dictionary<string, double[]>();
            string standard_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD2.Trim();
            string normal_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD3.Trim();
            string error = "";
            string IQ_File = ats.IQ_Wifi_File;
            bool tx_false = false;

            try
            {
                #region Delete normal pathloss
                if (File.Exists(normal_pathloss))
                {
                    try
                    {
                        File.Delete(normal_pathloss);
                    }
                    catch (Exception ex)
                    {
                        AddLog(ex.Message);
                        MessageBox.Show("Delete pathloss exception : " + ex.Message);
                        Environment.Exit(0);
                    }

                }
                #endregion

                PathLoss = common.ReadPathLoss(standard_pathloss, ref error);

                if (error != "")
                {
                    AddLog("Read PathLoss Error : " + error);
                    MessageBox.Show("Kiểm tra lại file " + standard_pathloss + "\r\nGiá trị không đúng định dạng hoặc có khoảng trắng !");
                    Environment.Exit(0);
                }

                foreach (string key in ats.IQLog.Keys)
                {
                    if (key.Contains(keyword))
                    {
                        IQ_Key.Add(key);
                    }
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");
                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                    string mcs = telnet.getMiddleString(key, "MCS", " ");
                    string bw = telnet.getMiddleString(key, "BW-", " ");
                    string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                    string json_name = ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_mcs" + mcs + "_a" + ant;

                    AddLog(json_name);

                    //if (!ats.limits.limits.ContainsKey(json_name))
                    //{
                    //    AddLog("Limits don't have " + json_name);
                    //    continue;
                    //}

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    double value = -99;
                    double TxPower = -99;
                    double CableLoss = -99;

                    string IQ_result = "FAIL";
                    string IQ_Path = ats.IQ_Wifi_Path;
                    string log_all = IQ_Path + "\\Log\\Log_all.txt";

                    foreach (string line in details)
                    {
                        //AddLog(line);
                        if (line.Contains("TX_POWER_DBM"))
                        {
                            string stxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                            TxPower = double.Parse(stxPower, CultureInfo.InvariantCulture);
                        }
                        if (line.Contains("CABLE_LOSS_DB_RET"))
                        {
                            string scableLoss = telnet.getMiddleString(line, ":", "dB").Trim();
                            CableLoss = double.Parse(scableLoss, CultureInfo.InvariantCulture);
                        }

                        if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                        {
                            AddLog(line);
                            string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                            value = double.Parse(svalue, CultureInfo.InvariantCulture);
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                tx_false = true;
                            }
                        }

                        if (line.Contains(spec_fail))
                        {
                            tx_false = true;
                        }

                    }

                    if (TxPower == -99 || CableLoss == -99 || value == -99)
                    {
                        AddLog(json_name + " : error - no signal.");
                        tx_false = true;
                        continue;
                    }


                    if (!PathLoss.ContainsKey(frequency))
                    {
                        AddLog(standard_pathloss + " don't have key " + frequency);
                        ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");
                        return false;
                    }

                    int iant = Convert.ToInt32(ant) - 1;
                    double[] PathLossValue = PathLoss[frequency];
                    //AddLog("Current pathloss of " + frequency + " : " + PathLoss[frequency].GetValue.t);
                    CableLoss = PathLossValue[iant] - (value - TxPower);   //更新PathLoss
                    PathLossValue[iant] = CableLoss;

                    PathLoss[frequency] = PathLossValue;
                    //AddLog("New pathloss of " + frequency + " : " + PathLoss[frequency].ToString());

                    ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                }

                if (tx_false)
                {
                    return false;
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                for (int j = 0; j < 3; j++)
                {
                    common.UpdatePathLoss(PathLoss, normal_pathloss, ref error);
                    if (File.Exists(normal_pathloss))
                    {
                        AddLog("save  " + normal_pathloss + " OK");
                        break;
                    }
                }
            }
            dos.TerminateProcess();
            dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
            dos.KillTaskProcess("cmd");
            dos.KillTaskProcess("Control_RFSwitch");
            return false;
        }

        public bool SRF_WiFiTransmitPowerTestTx_RealTime_Sweep(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();
            Dictionary<string, double[]> PathLoss = new Dictionary<string, double[]>();
            string standard_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD2.Trim();
            string normal_pathloss = ats.IQ_Wifi_Path + "\\" + ats.ListItems[i].Diag_CMD3.Trim();
            string error = "";
            string IQ_File = ats.IQ_Wifi_File;

            try
            {
                #region Delete normal pathloss
                if (File.Exists(normal_pathloss))
                {
                    try
                    {
                        File.Delete(normal_pathloss);
                    }
                    catch (Exception ex)
                    {
                        AddLog(ex.Message);
                        MessageBox.Show("Delete pathloss exception : " + ex.Message);
                        Environment.Exit(0);
                    }

                }
                #endregion

                PathLoss = common.ReadPathLoss(standard_pathloss, ref error);

                if (error != "")
                {
                    AddLog("Read PathLoss Error : " + error);
                    MessageBox.Show("Read PathLoss Error : " + error);
                    Environment.Exit(0);
                }

                foreach (string key in ats.IQLog.Keys)
                {
                    if (key.Contains(keyword))
                    {
                        IQ_Key.Add(key);
                    }
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");
                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                    string mcs = telnet.getMiddleString(key, "MCS", " ");
                    string bw = telnet.getMiddleString(key, "BW-", " ");
                    string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                    string json_name = ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_mcs" + mcs + "_a" + ant;

                    ////AddLog(json_name);

                    ////if (!ats.limits.limits.ContainsKey(json_name))
                    ////{
                    ////    AddLog("Limits don't have " + json_name);
                    ////    continue;
                    ////}

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    double value = -99;
                    double TxPower = -99;
                    double CableLoss = -99;

                    foreach (string line in details)
                    {
                        if (details.Contains("Skipped"))
                        {
                            continue;
                        }
                        if (line.Contains("TX_POWER_DBM"))
                        {
                            string stxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                            TxPower = double.Parse(stxPower, CultureInfo.InvariantCulture);
                        }
                        if (line.Contains("CABLE_LOSS_DB_RET"))
                        {
                            string scableLoss = telnet.getMiddleString(line, ":", "dB").Trim();
                            CableLoss = double.Parse(scableLoss, CultureInfo.InvariantCulture);
                        }

                        if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                        {
                            AddLog(line);
                            string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                            value = double.Parse(svalue, CultureInfo.InvariantCulture);
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                //ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                dos.TerminateProcess();
                                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                                dos.KillTaskProcess("cmd");
                                dos.KillTaskProcess("Control_RFSwitch");
                                return false;
                            }

                            ////if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            ////{
                            ////    AddLog("IQ lower spec different Limit lower spec !");
                            ////    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                            ////    dos.TerminateProcess();
                            ////    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                            ////    dos.KillTaskProcess("cmd");
                            ////    dos.KillTaskProcess("Control_RFSwitch");
                            ////    return false;
                            ////}

                            ////if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            ////{
                            ////    AddLog("IQ upper spec different Limit upper spec !");
                            ////    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                            ////    dos.TerminateProcess();
                            ////    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                            ////    dos.KillTaskProcess("cmd");
                            ////    dos.KillTaskProcess("Control_RFSwitch");
                            ////    return false;
                            ////}


                        }

                        //if (line.Contains(spec_fail))
                        //{
                        //    AddLog(line);
                        //    //ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        //    dos.TerminateProcess();
                        //    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        //    dos.KillTaskProcess("cmd");
                        //    dos.KillTaskProcess("Control_RFSwitch");
                        //    return false;
                        //}

                    }

                    if (TxPower == -99)
                    {
                        //AddLog("TxPower value is -99" + details);
                        ////ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        //dos.TerminateProcess();
                        //dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        //dos.KillTaskProcess("cmd");
                        //dos.KillTaskProcess("Control_RFSwitch");
                        //return false;
                        TxPower = 20;
                    }
                    if (value == -99)
                    {
                        //AddLog("value is -99" + details);
                        ////ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        //dos.TerminateProcess();
                        //dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        //dos.KillTaskProcess("cmd");
                        //dos.KillTaskProcess("Control_RFSwitch");
                        //return false;
                        value = 20;
                    }
                    //if (CableLoss == -99)
                    //{
                    //    AddLog("Cableloss value is -99");
                    //    //ats.AddToEeroAPI(json_name, false, "-1", i, true);
                    //    dos.TerminateProcess();
                    //    dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                    //    dos.KillTaskProcess("cmd");
                    //    dos.KillTaskProcess("Control_RFSwitch");
                    //    return false;
                    //}

                    if (!PathLoss.ContainsKey(frequency))
                    {
                        AddLog(standard_pathloss + " don't have key " + frequency);
                        //ats.AddToEeroAPI(json_name, false, "-1", i, true);
                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");
                        return false;
                    }

                    int iant = Convert.ToInt32(ant);
                    double[] PathLossValue = PathLoss[frequency];
                    CableLoss = PathLossValue[iant] - (value - TxPower);   //更新PathLoss
                    PathLossValue[iant] = CableLoss;

                    PathLoss[frequency] = PathLossValue;

                    //ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                for (int j = 0; j < 3; j++)
                {
                    common.UpdatePathLoss(PathLoss, normal_pathloss, ref error);
                    if (File.Exists(normal_pathloss))
                    {
                        AddLog("save  " + normal_pathloss + " OK");
                        break;
                    }
                }
            }
            dos.TerminateProcess();
            dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
            dos.KillTaskProcess("cmd");
            dos.KillTaskProcess("Control_RFSwitch");
            return false;
        }

        public bool SRF_WiFiTransmitPowerTestRx_RealTime(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            bool func_result = true;
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();

            try
            {
                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    return false;
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }
                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;

                    if (key.Contains("SENS") && !key.Contains("JAM"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        if (frequency.Equals("5630"))
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-86" + "_a" + ant;
                            targetPower = -86;
                        }
                        else if (frequency.Equals("5530"))
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-83" + "_a" + ant;
                            targetPower = -83;
                        }
                        else if (frequency.Equals("5570"))
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-80" + "_a" + ant;
                            targetPower = -80;
                        }
                        else
                        {
                            json_name = "sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;
                        }

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }

                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }    
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    if (key.Contains("5G JAM SENS"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        json_name = "5gjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    if (key.Contains("2G JAM SENS"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        if (frequency.Equals("5630"))
                        {
                            json_name = "2gjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-86" + "_a" + ant;
                            targetPower = -86;
                        }
                        else
                        {
                            json_name = "2gjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;
                        }

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    if (key.Contains("DDR JAMMING SENS"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();
                        string json_name = "";

                        double targetPower = -90;

                        if (frequency.Equals("2412") || frequency.Equals("2437") || frequency.Equals("2472"))
                        {
                            json_name = "ddjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-88" + "_a" + ant;
                            targetPower = -88;
                        }
                        else if (frequency.Equals("5530"))
                        {
                            json_name = "ddjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-83" + "_a" + ant;
                            targetPower = -83;
                        }
                        else if (frequency.Equals("5570"))
                        {
                            json_name = "ddjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-80" + "_a" + ant;
                            targetPower = -80;
                        }
                        else
                        {
                            json_name = "ddjam_sweep_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p-90" + "_a" + ant;
                        }

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                //ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                //break;
                            }
                        }
                        if (start_power != null && sensPower != null)
                        {
                            AddLog("targetPower: " + targetPower);
                            if (start_power == sensPower)
                            {
                                ats.AddToEeroAPI(json_name, true, "0", i, true);
                            }
                            else
                            {
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                            return false;
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    if (key.Contains("2G JAM PER"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        string json_name = "";

                        string power = "";
                        string svalue = "";

                        foreach (string line in details)
                        {
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                power = telnet.getMiddleString(line, ":", "dBm").Trim();

                                json_name = "2gjam_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p" + power + "_a" + ant;

                                AddLog(json_name);


                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }
                            }

                            if (line.Contains(spec_fail))
                            {
                                AddLog(line);
                                ats.AddToEeroAPI(json_name, false, "-1", i, true);
                                return false;
                            }
                        }
                        //AddLog(pathloss_json + " : " + CableLoss);
                        ats.AddToEeroAPI(json_name, true, svalue.ToString(), i, true);
                    }
                    if (key.Contains("5G JAM PER"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        string json_name = "";

                        string power = "";
                        string svalue = "";

                        foreach (string line in details)
                        {
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                power = telnet.getMiddleString(line, ":", "dBm").Trim();

                                json_name = "5gjam_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p" + power + "_a" + ant;

                                AddLog(json_name);


                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }
                            }

                            if (line.Contains(spec_fail))
                            {
                                AddLog(line);
                                ats.AddToEeroAPI(json_name, false, "-1", i, true);
                                return false;
                            }
                        }
                        //AddLog(pathloss_json + " : " + CableLoss);
                        ats.AddToEeroAPI(json_name, true, svalue.ToString(), i, true);
                    }
                    if (key.Contains("DDR JAMMING PER"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        string json_name = "";

                        string power = "";
                        string svalue = "";

                        foreach (string line in details)
                        {
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                power = telnet.getMiddleString(line, ":", "dBm").Trim();

                                json_name = "ddjam_" + ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p" + power + "_a" + ant;

                                AddLog(json_name);


                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }
                            }

                            if (line.Contains(spec_fail))
                            {
                                AddLog(line);
                                ats.AddToEeroAPI(json_name, false, "-1", i, true);
                                return false;
                            }
                        }
                        //AddLog(pathloss_json + " : " + CableLoss);
                        ats.AddToEeroAPI(json_name, true, svalue.ToString(), i, true);
                    }
                    if (!key.Contains("SENS") && !key.Contains("JAM"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string bw = telnet.getMiddleString(key, "BW-", " ");
                        string ant = key.Substring(key.IndexOf("ANT") + 3).Trim();

                        string json_name = "";

                        string power = "";
                        string svalue = "";

                        foreach (string line in details)
                        {
                            if (line.StartsWith("RX_POWER_DBM"))
                            {
                                power = telnet.getMiddleString(line, ":", "dBm").Trim();

                                json_name = ats.ListItems[i].Diag_CMD1 + "_f" + frequency + "_bw" + bw + "_p" + power + "_a" + ant;

                                AddLog(json_name);


                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    break;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].CUT0.Trim()))
                            {
                                AddLog(line);
                                svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].CUT1.Trim());
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }
                            }

                            if (line.Contains(spec_fail))
                            {
                                AddLog(line);
                                ats.AddToEeroAPI(json_name, false, "-1", i, true);
                                return false;
                            }
                        }
                        //AddLog(pathloss_json + " : " + CableLoss);
                        ats.AddToEeroAPI(json_name, true, svalue.ToString(), i, true);
                    }
                }
                if (func_result)
                {
                    ats.ListItems[i].TestValue = "PASS";
                    return true;
                }
                else
                {
                    ats.ListItems[i].TestValue = "FAIL";
                    return false;
                }
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

        public bool SRF_BluetoothTxTest_RealTime(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();
            Dictionary<string, string> PathLoss = new Dictionary<string, string>();
            string pathloss_path = ats.IQ_BLE_Path + "\\" + ats.ListItems[i].Diag_CMD4.Trim();
            string error = "";
            string IQ_File = ats.IQ_BLE_File;

            try
            {
                #region Delete pathloss
                if (File.Exists(pathloss_path))
                {
                    try
                    {
                        File.Delete(pathloss_path);
                    }
                    catch (Exception ex)
                    {
                        AddLog(ex.Message);
                        MessageBox.Show("Delete pathloss exception : " + ex.Message);
                        Environment.Exit(0);
                    }

                }
                #endregion

                foreach (string key in ats.IQLog.Keys)
                {
                    if (key.Contains(keyword))
                    {
                        IQ_Key.Add(key);
                    }
                }

                foreach (string key in IQ_Key)
                {
                    PathLoss = new Dictionary<string, string>();
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);

                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");

                        return false;
                    }

                    string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();

                    string json_name = ats.ListItems[i].Diag_CMD2 + "_f" + frequency;

                    AddLog(json_name);

                    if (!ats.limits.limits.ContainsKey(json_name))
                    {
                        AddLog("Limits don't have " + json_name);
                        continue;
                    }

                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;
                    double value = -99;
                    double TxPower = -99;
                    double CableLoss = -99;

                    string IQ_result = "FAIL";
                    string IQ_Path = ats.IQ_BLE_Path;
                    string log_all = IQ_Path + "\\Log\\Log_all.txt";

                    foreach (string line in details)
                    {

                        if (line.Contains(ats.ListItems[i].CUT0.Trim()))
                        {
                            //string stxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                            //TxPower = double.Parse(stxPower, CultureInfo.InvariantCulture);
                            TxPower = -5;
                        }
                        if (line.Contains(ats.ListItems[i].CUT1.Trim()))
                        {
                            string scableLoss = telnet.getMiddleString(line, ":", "dB").Trim();
                            CableLoss = double.Parse(scableLoss, CultureInfo.InvariantCulture);
                        }

                        if (line.StartsWith(ats.ListItems[i].Diag_CMD1.Trim()))
                        {
                            AddLog(line);
                            string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].Diag_CMD3.Trim());
                            value = double.Parse(svalue, CultureInfo.InvariantCulture);
                            string lower = telnet.getMiddleString(line, "(", ",").Trim();
                            string upper = telnet.getMiddleString(line, ",", ")").Trim();
                            if (line.Contains(spec_fail))
                            {
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);

                                dos.TerminateProcess();
                                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                                dos.KillTaskProcess("cmd");
                                dos.KillTaskProcess("Control_RFSwitch");

                                if (File.Exists(log_all))
                                {
                                    string sReadAll = File.ReadAllText(log_all);
                                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                    #region Generate IQ Log
                                    try
                                    {
                                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                        ats.GenerateIQLog(file_name, sReadAll, "BLE");
                                    }
                                    catch (Exception ex)
                                    {
                                        AddLog("Generate IQ log file exception : " + ex.Message);
                                    }
                                    #endregion
                                }

                                return false;
                            }

                            if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                            {
                                AddLog("IQ lower spec different Limit lower spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);

                                dos.TerminateProcess();
                                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                                dos.KillTaskProcess("cmd");
                                dos.KillTaskProcess("Control_RFSwitch");

                                if (File.Exists(log_all))
                                {
                                    string sReadAll = File.ReadAllText(log_all);
                                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                    #region Generate IQ Log
                                    try
                                    {
                                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                        ats.GenerateIQLog(file_name, sReadAll, "BLE");
                                    }
                                    catch (Exception ex)
                                    {
                                        AddLog("Generate IQ log file exception : " + ex.Message);
                                    }
                                    #endregion
                                }

                                return false;
                            }

                            if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                            {
                                AddLog("IQ upper spec different Limit upper spec !");
                                ats.AddToEeroAPI(json_name, false, svalue, i, true);

                                dos.TerminateProcess();
                                dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                                dos.KillTaskProcess("cmd");
                                dos.KillTaskProcess("Control_RFSwitch");

                                if (File.Exists(log_all))
                                {
                                    string sReadAll = File.ReadAllText(log_all);
                                    string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                    #region Generate IQ Log
                                    try
                                    {
                                        string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                        ats.GenerateIQLog(file_name, sReadAll, "BLE");
                                    }
                                    catch (Exception ex)
                                    {
                                        AddLog("Generate IQ log file exception : " + ex.Message);
                                    }
                                    #endregion
                                }

                                return false;
                            }
                        }

                        if (line.Contains(spec_fail))
                        {
                            AddLog(line);
                            ats.AddToEeroAPI(json_name, false, "-99", i, true);

                            dos.TerminateProcess();
                            dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                            dos.KillTaskProcess("cmd");
                            dos.KillTaskProcess("Control_RFSwitch");

                            if (File.Exists(log_all))
                            {
                                string sReadAll = File.ReadAllText(log_all);
                                string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                                #region Generate IQ Log
                                try
                                {
                                    string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                    ats.GenerateIQLog(file_name, sReadAll, "BLE");
                                }
                                catch (Exception ex)
                                {
                                    AddLog("Generate IQ log file exception : " + ex.Message);
                                }
                                #endregion
                            }

                            break;
                        }
                    }

                    if (TxPower == -99 || CableLoss == -99 || value == -99)
                    {
                        ats.AddToEeroAPI(json_name, false, "-99", i, true);

                        dos.TerminateProcess();
                        dos.KillTaskProcess(IQ_File.Replace(".exe", ""));
                        dos.KillTaskProcess("cmd");
                        dos.KillTaskProcess("Control_RFSwitch");

                        if (File.Exists(log_all))
                        {
                            string sReadAll = File.ReadAllText(log_all);
                            string sTime = DateTime.Now.ToString("yyyyMMddHHmmss");

                            #region Generate IQ Log
                            try
                            {
                                string file_name = ats.testDUT.mlbsn + "_" + ats.ListItems[i].API_NAME + "_" + DateTime.Now.ToString("HHmmss") + "_" + ats.testmode.ToString() + "_" + IQ_result;

                                ats.GenerateIQLog(file_name, sReadAll, "BLE");
                            }
                            catch (Exception ex)
                            {
                                AddLog("Generate IQ log file exception : " + ex.Message);
                            }
                            #endregion
                        }

                        return false;
                    }

                    CableLoss = CableLoss - (value - TxPower);

                    AddLog("CableLoss:" + CableLoss);
                    AddLog("frequency:" + frequency);

                    PathLoss.Add(frequency, CableLoss.ToString());

                    ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                }

                foreach (KeyValuePair<string, string> item in PathLoss)
                {
                    AddLog($"Key: {item.Key}, Value: {item.Value}");
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
                for (int j = 0; j < 3; j++)
                {
                    common.UpdatePathLoss(PathLoss, pathloss_path, ref error);
                    if (File.Exists(pathloss_path))
                    {
                        AddLog("save  " + pathloss_path + " OK");
                        break;
                    }
                }
            }

            return false;
        }

        public bool SRF_BluetoothRxTest_RealTime(int i, int retry)
        {
            ats.ListItems[i].TestValue = "FAIL";
            string keyword = ats.ListItems[i].Diag_CMD;
            List<string> IQ_Key = new List<string>();

            try
            {
                if (ats.IQLog.ContainsKey("SUMMARY"))
                {
                    List<string> details = ats.IQLog["SUMMARY"];
                    foreach (string key in details)
                    {
                        if (key.Contains(keyword) && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                        if (key.Contains("RX_SWEEP_LE") && !key.Contains("[Skipped]"))
                        {
                            IQ_Key.Add(key.Substring(0, key.IndexOf(":")).Trim());
                        }
                    }
                }
                else
                {
                    return false;
                }

                foreach (string key in IQ_Key)
                {
                    if (!ats.IQLog.ContainsKey(key))
                    {
                        AddLog("ats.IQLog don't have key : " + key);
                        return false;
                    }
                    List<string> details = ats.IQLog[key];
                    string spec_fail = ats.ListItems[i].Spec;

                    if (key.Contains("SWEEP"))
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string json_name = "";

                        double targetPower = -90;

                        json_name = "sweep_" + ats.ListItems[i].Diag_CMD2 + "_f" + frequency + "_p-72";

                        AddLog(json_name);

                        if (!ats.limits.limits.ContainsKey(json_name))
                        {
                            AddLog("Limits don't have " + json_name);
                            break;
                        }

                        double? start_power = null;
                        double? sensPower = null;

                        foreach (string line in details)
                        {
                            if (line.Contains("START_POWER_LEVEL_DBM"))
                            {
                                start_power = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("startPower: " + start_power);
                            }
                            else if (line.Contains("SENS_POWER_LEVEL_DBM"))
                            {
                                sensPower = Convert.ToDouble(line.Split(':')[1].Trim().Split(' ')[0]);
                                AddLog("sensPower: " + sensPower);
                                ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                                break;
                            }
                        }
                        //if (start_power != null && sensPower != null)
                        //{
                        //    AddLog("targetPower: " + targetPower);
                        //    if (start_power == sensPower)
                        //    {
                        //        ats.AddToEeroAPI(json_name, false, "0", i, true);
                        //        return false;
                        //    }
                        //    else
                        //    {
                        //        if (sensPower > targetPower)
                        //        {
                        //            ats.AddToEeroAPI(json_name, false, sensPower.ToString(), i, true);
                        //            return false;
                        //        }
                        //        else
                        //        {
                        //            ats.AddToEeroAPI(json_name, true, sensPower.ToString(), i, true);
                        //        }
                        //    }    
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Không tìm thấy đủ dữ liệu để tính toán.");
                        //    return false;
                        //}
                    }
                    else
                    {
                        string frequency = common.GetStringByRegex(key, @"\s\d{4}\s").Trim();
                        string json_name = "";

                        double value = -99;

                        foreach (string line in details)
                        {
                            if (line.Contains(ats.ListItems[i].CUT0.Trim()))
                            {
                                string rxPower = telnet.getMiddleString(line, ":", "dBm").Trim();
                                json_name = ats.ListItems[i].Diag_CMD2 + "_f" + frequency + "_p" + rxPower;

                                AddLog(json_name);

                                if (!ats.limits.limits.ContainsKey(json_name))
                                {
                                    AddLog("Limits don't have " + json_name);
                                    continue;
                                }
                            }

                            if (line.StartsWith(ats.ListItems[i].Diag_CMD1.Trim()))
                            {
                                AddLog(line);
                                string svalue = telnet.getMiddleString(line, ":", ats.ListItems[i].Diag_CMD3.Trim());
                                value = double.Parse(svalue, CultureInfo.InvariantCulture);
                                string lower = telnet.getMiddleString(line, "(", ",").Trim();
                                string upper = telnet.getMiddleString(line, ",", ")").Trim();
                                if (line.Contains(spec_fail))
                                {
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (lower != ats.limits.limits[json_name].lower_limit.Trim())
                                {
                                    AddLog("IQ lower spec different Limit lower spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                if (upper != ats.limits.limits[json_name].upper_limit.Trim())
                                {
                                    AddLog("IQ upper spec different Limit upper spec !");
                                    ats.AddToEeroAPI(json_name, false, svalue, i, true);
                                    return false;
                                }

                                ats.AddToEeroAPI(json_name, true, value.ToString(), i, true);
                                break;
                            }

                            if (line.Contains(spec_fail))
                            {
                                AddLog(line);
                                ats.AddToEeroAPI(json_name, false, "-1", i, true);
                                break;
                            }

                        }
                    }
                }

                ats.ListItems[i].TestValue = "PASS";
                return true;

            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
                ats.AddLog(ex.StackTrace);
            }
            finally
            {
            }

            return false;
        }

    }
}

using EnterpriseDT.Net.Ftp;
using EnterpriseDT.Util;
using Microsoft.Win32;
using NetFwTypeLib;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using PTSC;
using SimpleTCP;
using Sona;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.IO.Ports;
using System.Linq;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;
//using static System.Windows.Forms.VisualStyles.VisualStyleElement;
//using EnterpriseDT.Net.Ftp; 

namespace ATSTemplate
{
    public partial class Form1 : Form
    {
        private AutoResetEvent WriteLogEvent = new AutoResetEvent(true);
        public TestMode testmode;
        public SFCS_mode SFCSmode = SFCS_mode.ON;
        private Thread _test;
        public string _Type = "";
        public string mo_1p = "";
        public string no_dhcp = "";
        public string Current_MO = "";
        public string _station = "";
        public string _PN = "";
        public int _SendAPI = 1;
        public string _MBLTPN = "";
        private string BuildName = "";
        public string _Product = "";
        private string FailNoOpenFixture = "";
        public Detail _formDetail;
        public List<ItemInfo> ListItems;
        public string LogFilePath = @"D:\AmbitLog\";
        public string LogFileName = "";
        public string log_time = "";
        public Status _status;
        private string version = "1.0.1";
        private int testTime = 0;
        public string _MO = "";
        private string PC_NAME = "";
        private string sfis_log_path = @"D:\SFIS_LOG\";
        public DUT testDUT = new DUT();
        public string sfis_to_ui = "";
        public string ui_to_sfis = "";
        public string error_code = "";
        public string error_description = "";
        private string customer_error_code = "";
        private string customer_error_des = "";
        private string swarning = "";
        private string py_get_limit = "";
        private string py_send_api = "";
        public Limits limits;
        public string current_directory = Application.StartupPath;
        private TestFunction tf;
        private TestMode config_testmode;
        private string Stage_mode = "";
        private string SNHead = "";
        //private string api_mode = "";
        private string start_time = "";
        private string finish_time = "";
        private int ItemTestTime = 0;
        private string CurrentItem = "";
        private string LogAPIPath = "";

        private string csv_txtlog = "";
        private string csv_jsonlog = "";
        private string csv_ble = "";
        private string csv_wifi = "";
        private string csv_cali = "";

        public bool waive_6g = false;
        public int waive_6g_flag = Convert.ToInt32(IO_ini.ReadIniFile(".//Setting", "Setting", "Waive_6G_Flag", "0"));

        public bool retest_5gcal = false;
        public bool retest_Xtalcal = false;

        public string IQ_BLE_Path = "";
        public string IQ_Wifi_Path = "";
        public string IQ_BLE_File = "";
        public string IQ_Wifi_File = "";
        public string BLE_Testplan = "BLE_Script.txt";
        public string Wifi_TestPlan = "WIFI_Script.txt";
        public string PathLossBLEFileName = "";
        public string PathLossWifiFileName = "";
        public string IQ_Port = "";
        public string IQ_SN = "";
        public string IQ_model = "";
        private string BLE_Log = "";
        private string WIFI_Log = "";
        public string Cali_Log = "";
        public string RX_Cali_Log = "";
        public string Xtal_Cali_Log = "";
        private List<string> BlePort = new List<string> { "1A", "1B", "2A", "2B", "3A", "3B", "4A", "4B" };
        private List<string> WifiPort = new List<string> { "RF1A", "RF1B", "RF2A", "RF2B", "RF3A", "RF3B", "RF4A", "RF4B" };

        public string mydas_ip = "";

        private string sfis_connect = "http://10.90.0.40/sfcapi/api/connect";
        private string sfis_final = "http://10.90.0.40/sfcapi/api/connectfinal";

        private delegate void dSetLabelText(Label lb, string text);
        private delegate void dSetRtbText(RichTextBox rtb, string text);

        //private List<API_TestItem> test_items_json = new List<API_TestItem>();
        private Dictionary<string, API_TestItem> test_items_json = new Dictionary<string, API_TestItem>();
        private Dictionary<string, string> ErrorCodeList = new Dictionary<string, string>();
        private Dictionary<string, Golden> GoldenList = new Dictionary<string, Golden>();
        public Dictionary<string, List<string>> IQLog = new Dictionary<string, List<string>>();
        private Dictionary<string, string> CSV = new Dictionary<string, string>();

        public string IQFailKey = "";
        public string IQEndItem = "";
        private Loading loadform;

        private FtpClient ftpPathLoss = null;
        private string ftpPathLoss_IP = "";
        private string ftpPathLoss_User = "";
        private string ftpPathLoss_Password = "";

        private FtpClient ftpLog = null;
        private string ftpLog_IP = "";
        private string ftpLog_User = "";
        private string ftpLog_Password = "";

        private FtpClient customer_ftp = null;
        private string customer_ftp_IP = "";
        private string customer_ftp_User = "";
        private string customer_ftp_Password = "";

        private string sdebug = "";
        private string ABX = "";
        private string JES3 = "";

        private bool DebugProgram = false;

        public bool GoldenTest = false;

        private DOS dos = new DOS();

        private string Tools = "";
        private string ToolPath = "";
        private string ToolName = "";

        private string loop = "0";
        private int loopCount = 0;
        private int loopDelay = 0;

        private string csv_ver = "";

        public string AutoScan_Flag = "";
        private string AutoScan_Signal = "";

        private AutoScan objAutoScan;

        private MSerialPort fix = new MSerialPort();

        private Telnet telnet = new Telnet();

        private string Fix_COM = "";
        private string Fix_Baudrate = "";

        private Thread _WaitDUT;
        private bool bWaitDUT = true;

        private Thread _WaitDUT2;

        private string NSCAN_Flag = "";
        private string NSCAN_COM = "";
        private SerialPort nscan = null;
        private string ns_BaudRate = "9600";
        private string ns_start = "";
        private string ns_stop = "";

        private string Main_info = "";
        private string Detail_info = "Still not config";
        private string Error_info = "";

        public SimpleTcpClient cl;
        public int Iperf_sv_flag = 0;
        public string Iperf_IP = "";

        private string MO = "";

        public int t_cpu_0 = 0;
        public int t_cpu_3 = 0;
        public int t_5g_0 = 0;
        public int t_5g_3 = 0;
        public int t_6g_0 = 0;
        public int t_6g_3 = 0;
        public int t_eth_0 = 0;
        public int t_eth_3 = 0;

        private double total_pass_qty = 0;
        private double total_fail_qty = 0;

        private string fail_value = "";

        public int fail_count = 0;
        public int fail_fixclose_count = 0;

        public bool fixture_issue = false;
        public bool CLOSE_DOOR_FAIL = false;
        public bool DUT_NOT_PUTIN = false;
        public bool DOWN_FAIL = false;
        public bool MOTOR_IN_FAIL = false;

        public bool parselog_error = false;

        private string fail_list = "";

        private bool isLockScreenShowing = false;

        public string TPG_Checksum = "";

        public double dd_speed_1 = 0;
        public double dd_speed_2 = 0;
        public double dd_speed_3 = 0;


        private void Fix_DataReceived(object sender, MyEventArgs e)
        {
            AddLog(e.Received, LogType.FIXTURE);
        }

        private void Telnet_DataReceived(object sender, MyEventArgs e)
        {
            AddLog(e.Received, LogType.DUT);
        }

        public Form1()
        {
            telnet.DataReceived += Telnet_DataReceived;
            Thread ShowLoadFormThread = new Thread(new ThreadStart(StartForm));
            ShowLoadFormThread.Start();
            InitializeComponent();
        }

        public void StartForm()
        {
            loadform = new Loading(this);
            loadform.ShowDialog();
        }
        private string ns_datare = "";
        public bool NS_Open(string comport, string baudrate, ref string error, bool rtsEnable = false, bool dtrEnable = false)
        {
            try
            {
                error = "";
                NSCAN_COM = comport;
                ns_BaudRate = baudrate;
                nscan = new SerialPort(NSCAN_COM, Convert.ToInt32(ns_BaudRate), Parity.None, 8, StopBits.One);
                nscan.RtsEnable = rtsEnable;
                nscan.DtrEnable = dtrEnable;

                if (nscan.IsOpen)
                {
                    nscan.Close();
                }

                nscan.WriteBufferSize = 8192;
                nscan.ReadBufferSize = 8192;
                nscan.Open();
                nscan.ReadTimeout = 5000;
                nscan.WriteTimeout = 5000;
                nscan.DataReceived += Nscan_DataReceived;
                return true;
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                return false;
            }
        }

        private void Nscan_DataReceived(object sender, SerialDataReceivedEventArgs e)
        {
            ns_datare = "";
            SerialPort sp1 = (SerialPort)sender;
            ns_datare += sp1.ReadExisting();
            //AddLog("Scan data : " + ns_datare);
            //SetLabelText(lblStatus,"Scan data : " + ns_datare.Trim());
        }
        private string CalculateChecksum(string filePath)
        {
            using (var stream = File.OpenRead(filePath))
            {
                MD5 md5 = MD5.Create();
                byte[] checksumBytes = md5.ComputeHash(stream);
                StringBuilder sb = new StringBuilder();
                for (int i = 0; i < checksumBytes.Length; i++)
                {
                    sb.Append(checksumBytes[i].ToString("X2"));
                }
                string checksum = sb.ToString();
                return checksum.Substring(checksum.Length - 8);
            }
        }
        static string GetLocalIPAddressStartingWith(string prefix)
        {
            var host = Dns.GetHostEntry(Dns.GetHostName());
            foreach (var ip in host.AddressList)
            {
                if (ip.AddressFamily == AddressFamily.InterNetwork && ip.ToString().StartsWith(prefix))
                {
                    return ip.ToString();
                }
            }
            return null; // Không tìm thấy IP phù hợp
        }
        private void Form1_Load(object sender, EventArgs e)
        {
            try
            {
                TPG_Checksum = CalculateChecksum(Application.ExecutablePath);
                File.WriteAllText(current_directory + "\\tpgmd5.txt", TPG_Checksum);

                isLockScreenShowing = false;
                fail_count = 0;
                fail_fixclose_count = 0;
                InitUI();
                checkDebug();

                //if (!Environment.MachineName.ToUpper().Equals("SCAN-WIFI"))
                //{
                //    string registryPath = @"Software\" + _Product + "\\" + _station;
                //    NSCAN_Flag = Registry.GetValue(@"HKEY_CURRENT_CONFIG\" + registryPath, "Scanner", null) as string;
                //    if (NSCAN_Flag == null)
                //    {
                //        Registry.CurrentConfig.CreateSubKey(registryPath).SetValue("Scanner", "1");
                //        NSCAN_Flag = "1";
                //    }
                //}
                if (!Environment.MachineName.ToUpper().Equals("SCAN-WIFI"))
                {
                    string registryPath = @"TPG\" + _Product + "\\" + _station;
                    using (RegistryKey key = Registry.CurrentUser.CreateSubKey(registryPath))
                    {
                        if (key != null)
                        {
                            NSCAN_Flag = key.GetValue("Scanner") as string;
                            if (NSCAN_Flag == null)
                            {
                                key.SetValue("Scanner", "1");
                                NSCAN_Flag = "1";
                            }
                        }
                    }
                }
                if (_station == "MBFT")
                {
                    contextMenuStrip1.Enabled = false;
                }
                if (_station != "RTT")
                {
                    goldenToolStripMenuItem.Visible = false;
                }

                var ipAddress = GetLocalIPAddressStartingWith("10.90");
                if (!string.IsNullOrEmpty(ipAddress))
                {
                    lblServerIP.Text = ipAddress;
                }
                else
                {
                    lblServerIP.Text = "Server error";
                }

                InitEQ();
                CheckAmbitVersion();
                ReadAmbitConfig();
                ReadErrorCode();
                ReadCSV_Template();
                ReadGolden();

                //Run CPU_Temperature.exe
                if (!IsProcessRunning("CPU_Temperature"))
                {
                    Process.Start(@".\CPU_Temperature.exe");
                }
                Process.Start(@".\RemoveDesktopFiles.exe");
                if (DebugProgram)
                {
                    InitialLimit(current_directory + @"\python\limits1.json");
                }
                else
                {
                    InitialLimit(current_directory + @"\python\limits.json");
                }
                tf = new TestFunction(this);
                loadform.bClose = true;

                if (AutoScan_Flag == "1" && _station == "MBLT")
                {
                    _WaitDUT = new Thread(WaitDUT);
                    _WaitDUT.IsBackground = true;
                    _WaitDUT.Start();
                }

                if (NSCAN_Flag == "1")
                {
                    _WaitDUT2 = new Thread(WaitDUT2);
                    _WaitDUT2.IsBackground = true;
                    _WaitDUT2.Start();
                }
                if (Iperf_sv_flag == 1)
                {
                    cl = new SimpleTcpClient();
                    cl.StringEncoder = Encoding.UTF8;
                    cl.DataReceived += Cl_DataReceived;
                }

                Thread openCPUtool = new Thread(CPU_Temperature_monitor);
                openCPUtool.IsBackground = true;
                openCPUtool.Start();

                if (_station == "MBFT")
                {
                    try
                    {
                        string received = "";
                        string error = "";

                        if (!OpenPort("COM9"))
                        {
                            AddLog("Open COM Fail !!!");
                            if (error != "")
                            {
                                AddLog(error);
                            }
                            return;
                        }
                        AddLog("Open COM9 PASS !!!");
                        AddLog("outp off", LogType.FIXTURE);
                        SendCommand("outp off", out received);
                    }
                    catch (Exception ex)
                    {
                        AddLog(ex.Message);
                        AddLog(ex.StackTrace);
                    }
                    finally
                    {
                        ClosePort();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n" + ex.StackTrace);
                Environment.Exit(0);
            }
        }

        public string iperf_datare = "";
        private void Cl_DataReceived(object sender, SimpleTCP.Message e)
        {
            iperf_datare = "";
            iperf_datare += e.MessageString;
            AddLog(e.MessageString);
        }

        private delegate void dActive();
        public void Active()
        {
            if (this.InvokeRequired)
            {
                dActive d = new dActive(Active);
                this.Invoke(d);
            }
            else
            {
                this.Activate();
            }
        }

        private void InitUI()
        {
            try
            {
                ChangeTestMode(TestMode.Production);
                ChangeSFCSMode(SFCS_mode.ON);
                ChangeStatus(Status.READY);

                PC_NAME = Environment.MachineName;

                mo_1p = IO_ini.ReadIniFile("Setting", "Setting", "OnePoint", "");
                no_dhcp = IO_ini.ReadIniFile("Setting", "Setting", "NoDHCP", "");
                _station = IO_ini.ReadIniFile("Setting", "Setting", "Station", "");
                _Product = IO_ini.ReadIniFile("Setting", "Setting", "Product", "");
                _PN = IO_ini.ReadIniFile("Setting", "Setting", "PN", "");
                _SendAPI = Convert.ToInt32(IO_ini.ReadIniFile("Setting", "Setting", "Send_API", "1"));
                _MBLTPN = IO_ini.ReadIniFile("Setting", "Setting", "MBLTPN", "");
                _MO = IO_ini.ReadIniFile("Setting", "Setting", "MO", "").Trim();
                sfis_to_ui = IO_ini.ReadIniFile("Setting", "SFIS", "SFIS_TO_UI", "");
                ui_to_sfis = IO_ini.ReadIniFile("Setting", "SFIS", "UI_TO_SFIS", "");
                py_get_limit = IO_ini.ReadIniFile("Setting", "API", "Get_Limit", "");
                py_send_api = IO_ini.ReadIniFile("Setting", "API", "Upload_API", "");
                Stage_mode = IO_ini.ReadIniFile("Setting", "Setting", "Stage_Mode", "");
                AutoScan_Flag = IO_ini.ReadIniFile("Setting", "AutoScan", "Flag", "0");
                AutoScan_Signal = IO_ini.ReadIniFile("Setting", "AutoScan", "Signal", "NONE");

                FailNoOpenFixture = IO_ini.ReadIniFile("Setting", "Setting", "FailNoOpenFixture", "0");

                Fix_COM = IO_ini.ReadIniFile("Setting", "Fixture", "COM", "");
                Fix_Baudrate = IO_ini.ReadIniFile("Setting", "Fixture", "Baudrate", "");

                //NSCAN_Flag = IO_ini.ReadIniFile("Setting", "N_SCAN", "Flag", "0");
                NSCAN_COM = IO_ini.ReadIniFile("Setting", "N_SCAN", "COM", "COM6");
                ns_start = IO_ini.ReadIniFile("Setting", "N_SCAN", "Start", "164D0D303430314430362E");
                ns_stop = IO_ini.ReadIniFile("Setting", "N_SCAN", "Stop", "164D0D303430314430352E");

                SNHead = IO_ini.ReadIniFile("Setting", "Setting", "SN_Head", "XXX");
                sfis_connect = IO_ini.ReadIniFile("Setting", "SFIS", "Connect", "");
                sfis_final = IO_ini.ReadIniFile("Setting", "SFIS", "Final", "");
                IQ_BLE_Path = IO_ini.ReadIniFile("Setting", "IQ", "IQ_BLE_Path", "");
                IQ_BLE_File = IO_ini.ReadIniFile("Setting", "IQ", "IQ_BLE_File", "");
                IQ_Wifi_Path = IO_ini.ReadIniFile("Setting", "IQ", "IQ_Wifi_Path", "");
                IQ_Wifi_File = IO_ini.ReadIniFile("Setting", "IQ", "IQ_Wifi_File", "");

                mydas_ip = IO_ini.ReadIniFile("AutoDL_Setting", "Setting", "Server_IP", "10.90.10.168");

                ftpPathLoss_IP = IO_ini.ReadIniFile("Setting", "PathLoss", "FTP_IP", "");
                ftpPathLoss_User = IO_ini.ReadIniFile("Setting", "PathLoss", "FTP_User", "");
                ftpPathLoss_Password = IO_ini.ReadIniFile("Setting", "PathLoss", "FTP_Pass", "");

                ftpLog_IP = IO_ini.ReadIniFile("Setting", "FTPLOG", "FTP_IP", "");
                ftpLog_User = IO_ini.ReadIniFile("Setting", "FTPLOG", "FTP_User", "");
                ftpLog_Password = IO_ini.ReadIniFile("Setting", "FTPLOG", "FTP_Pass", "");

                customer_ftp_IP = IO_ini.ReadIniFile("Public_Setting", "Customer-FTP", "IP", "");
                customer_ftp_User = IO_ini.ReadIniFile("Public_Setting", "Customer-FTP", "USER", "");
                customer_ftp_Password = IO_ini.ReadIniFile("Public_Setting", "Customer-FTP", "PASS", "");

                Tools = IO_ini.ReadIniFile("Setting", "Tools", "Tools", "0");
                ToolPath = IO_ini.ReadIniFile("Setting", "Tools", "Path", "");
                ToolName = IO_ini.ReadIniFile("Setting", "Tools", "Name", "");

                loop = IO_ini.ReadIniFile("Setting", "Setting", "Loop", "0");
                loopCount = Convert.ToInt32(IO_ini.ReadIniFile("Setting", "Setting", "LoopCount", "1"));
                loopDelay = Convert.ToInt32(IO_ini.ReadIniFile("Setting", "Setting", "LoopDelay", "1"));

                Iperf_sv_flag = Convert.ToInt32(IO_ini.ReadIniFile("Setting", "IperfServer", "Flag", "0"));
                Iperf_IP = IO_ini.ReadIniFile("Setting", "IperfServer", "IP", "10.0.0.2");

                sdebug = IO_ini.ReadIniFile("Setting", "Setting", "Debug", "");
                ABX = IO_ini.ReadIniFile("Setting", "Setting", "ABX", "");
                JES3 = IO_ini.ReadIniFile("Setting", "Setting", "JES3", "");

                MO = IO_ini.ReadIniFile("Setting", "Setting", "MO", "");

                BuildName = IO_ini.ReadIniFile("Public_Setting", "Setting", "BuildName", "");

                _Type = IO_ini.ReadIniFile("Setting", "Setting", "Type", "Normal");

                if (_station == "MBFT")
                {
                    ftpPathLoss = new FtpClient(ftpPathLoss_IP, ftpPathLoss_User, ftpPathLoss_Password);
                }

                ftpLog = new FtpClient(ftpLog_IP, ftpLog_User, ftpLog_Password);
                customer_ftp = new FtpClient(customer_ftp_IP, customer_ftp_User, customer_ftp_Password);

                string test_mode = IO_ini.ReadIniFile("Setting", "Setting", "Test_Mode", "").ToLower();
                switch (test_mode)
                {
                    case "production":
                        config_testmode = TestMode.Production;
                        ChangeTestMode(TestMode.Production);
                        break;
                    case "rma":
                        config_testmode = TestMode.RMA;
                        ChangeTestMode(TestMode.RMA);
                        break;
                    case "reliability":
                        config_testmode = TestMode.RELIABILITY;
                        ChangeTestMode(TestMode.RELIABILITY);
                        break;
                }


                lblTestTime.Text = testTime.ToString();
                if (!string.IsNullOrEmpty(_MBLTPN.Trim()))
                {
                    lblPN.Text = _MBLTPN;
                }
                else
                {
                    lblPN.Text = _PN;
                }
                lblType.Text = _Type;
                lblBuildName.Text = BuildName;
                total_pass_qty = 0;
                total_fail_qty = 0;
                lblErrorCode.Text = "";
                lblTestIem.Text = "";
                fail_list = "";
                old_sn = "";
                lblPCName.Text = PC_NAME;
                DateTime buildDate = new FileInfo(Assembly.GetExecutingAssembly().Location).LastWriteTime;
                this.Text = _Product + " - " + _PN + " - " + _station + " - " + version + " - AutoDl at : " + buildDate;
                _formDetail = new Detail(this);
                _formDetail.Show();
                testDUT = new DUT();
                SetTime();
                LogFilePath = LogFilePath + _Product + "\\" + _PN + "\\";
            }
            catch (Exception ex)
            {
                MessageBox.Show("InitUI Exception : " + ex.Message);
                Environment.Exit(0);
            }

        }
        public static string HexToStr(string s)
        {
            string empty = string.Empty;
            s = s.Replace(" ", "");
            byte[] bytes = new byte[s.Length / 2];
            int num1 = 0;
            for (int startIndex = 0; startIndex < s.Length; startIndex += 2)
            {
                try
                {
                    bytes[num1++] = Convert.ToByte(s.Substring(startIndex, 2), 16);
                }
                catch
                {
                }
            }
            return Encoding.Default.GetString(bytes).Replace("\0", "");
        }
        private void sendSerailPortData(string data)
        {
            if (nscan.IsOpen)
            {
                try
                {
                    byte[] bytes = Encoding.GetEncoding("GB2312").GetBytes(data);
                    int length = bytes.Length;
                    nscan.Write(bytes, 0, length);
                    //AddLog(data);
                }
                catch
                {
                    AddLog("Send Scaner COM fail");
                }
            }
            else
            {
                try
                {
                    string error1 = "";
                    if (!NS_Open(NSCAN_COM, ns_BaudRate, ref error1))
                    {
                        MessageBox.Show("Open Scaner (" + NSCAN_COM + ") Fail !!\r\n" + error1);
                        Environment.Exit(0);
                    }
                    byte[] bytes = Encoding.GetEncoding("GB2312").GetBytes(data);
                    int length = bytes.Length;
                    nscan.Write(bytes, 0, length);
                    //AddLog(data);
                }
                catch
                {
                    AddLog("Send Scaner COM fail");
                }
            }
            AddLog("Send to scaner : " + data);
        }
        private void InitEQ()
        {
            try
            {
                if (DebugProgram)
                {
                    return;
                }
                dos.KillTaskProcess(ToolName.Replace(".exe", "").Trim());
                Thread.Sleep(300);
                ReNameFile();

                if (!DownloadLimit())
                {
                    MessageBox.Show("Download Limit Fail !\r\nKhông tải được file limit !");
                    Environment.Exit(0);
                }

                if (AutoScan_Flag == "1" && _station == "MBLT")
                {
                    objAutoScan = new AutoScan(this);
                    if (!objAutoScan.InitScanner())
                    {
                        MessageBox.Show("InitScanner Fail !");
                        Environment.Exit(0);
                    }
                    string error = "";
                    if (!fix.Open(Fix_COM, Fix_Baudrate, ref error))
                    {
                        MessageBox.Show("Open Fixture (" + Fix_COM + ") Fail !!\r\n" + error);
                        Environment.Exit(0);
                    }
                }
                if (NSCAN_Flag == "1")
                {
                    string error1 = "";
                    if (!NS_Open(NSCAN_COM, ns_BaudRate, ref error1))
                    {
                        MessageBox.Show("Open Scaner (" + NSCAN_COM + ") Fail !!\r\n" + error1);
                        Environment.Exit(0);
                    }
                    string cmd = HexToStr(ns_start.Trim());
                    sendSerailPortData(cmd);

                }
                #region Open Tool
                if (Tools == "1")
                {
                    string sReceive = "";
                    try
                    {
                        //dos.KillTaskProcess(ToolName.Replace(".exe", "").Trim());
                        //Thread.Sleep(500);
                        if (!dos.CheckTaskProcess(ToolName.Replace(".exe", "").Trim()))
                        {
                            //dos.KillTaskProcess("QPSTServer");
                            //Thread.Sleep(200);
                            //File.Copy("D:\\AmbitUI\\QPSTServer.config", "C:\\Users\\Administrator\\AppData\\Local\\QPST\\QPSTServer.config",true);
                            dos.ExecuteDOSCommand(ToolPath + "\\" + ToolName, "", false, ref sReceive, 10, true);
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message);
                        Environment.Exit(0);
                    }
                }
                #endregion
                if (_station == "MBFT" || _station == "SRF")
                {
                    if (!File.Exists("IQConfig.csv"))
                    {
                        MessageBox.Show("IQConfig.csv not exists !!\r\nKhông có file IQConfig.csv !!");
                        Environment.Exit(0);
                    }

                    if (!ReadIQConfig())
                    {
                        MessageBox.Show("Read IQConfig FAIL !!");
                        Environment.Exit(0);
                    }

                    string error = "";
                    if (!GenerateIQScript(ref error))
                    {
                        MessageBox.Show("Generate IQ Script FAIL !\r\n" + error);
                        Environment.Exit(0);
                    }
                }

                if (_station == "MBFT")
                {
                    if (!DowloadPathLoss())
                    {
                        Environment.Exit(0);
                    }
                }

                if (_station == "SRF")
                {
                    if (!File.Exists(IQ_Wifi_Path + "\\Control_RFSwitch.exe"))
                    {
                        File.Copy(@".\Control_RFSwitch.exe", IQ_Wifi_Path + "\\Control_RFSwitch.exe");
                    }
                    if (!File.Exists(IQ_BLE_Path + "\\Control_RFSwitch.exe"))
                    {
                        File.Copy(@".\Control_RFSwitch.exe", IQ_BLE_Path + "\\Control_RFSwitch.exe");
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show("Init EQ Exception : " + ex.Message);
                Environment.Exit(0);
            }
        }

        private void ReNameFile()
        {
            try
            {
                string[] files = Directory.GetFiles(current_directory);
                foreach (string file in files)
                {
                    if (Path.GetExtension(file) == ".ddl")
                    {
                        try
                        {
                            if (File.Exists(file.Replace(".ddl", ".dll")))
                            {
                                File.Delete(file.Replace(".ddl", ".dll"));
                            }
                            File.Move(file, file.Replace(".ddl", ".dll"));
                        }
                        catch { }
                    }
                    else if (Path.GetExtension(file) == ".exx")
                    {
                        try
                        {
                            if (File.Exists(file.Replace(".exx", ".exe")))
                            {
                                File.Delete(file.Replace(".exx", ".exe"));
                            }
                            File.Move(file, file.Replace(".exx", ".exe"));
                        }
                        catch (Exception ex) { MessageBox.Show(ex.Message); }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Rename File Exception : " + ex.Message);
            }
        }
        private bool DowloadPathLoss()
        {
            try
            {
                string error = "";
                string server_path = "/CONFIG/" + _Product + "/PathLoss/" + _station + "/";
                string ble_file = PC_NAME + "_BLE_path_loss.csv";
                string wifi_file = PC_NAME + "_Wifi_path_loss.csv";
                string local_ble = IQ_BLE_Path + "\\" + PathLossBLEFileName;
                string local_wifi = IQ_Wifi_Path + "\\" + PathLossWifiFileName;
                ftpPathLoss.ConnectServer();

                //MessageBox.Show("wifi_file = " + server_path + wifi_file + "\r\n" + "local_wifi = " + local_wifi);


                //if (!ftpPathLoss.Download(server_path + ble_file, local_ble, ref error))
                //{
                //    MessageBox.Show("Download BLE PathLoss Fail : " + error);
                //    return false;
                //}

                // MessageBox.Show("wifi_file = " + server_path + wifi_file + "\r\n" + "local_wifi = " + local_wifi);

                if (!ftpPathLoss.Download(server_path + wifi_file, local_wifi, ref error))
                {
                    MessageBox.Show("Download WIFI PathLoss Fail : " + error);
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Dowload PathLoss Exception : " + ex.Message);
                return false;
            }
            finally
            {
                ftpPathLoss.Close();
            }
        }

        private bool DownloadLimit()
        {
            try
            {
                string error = "";
                string received = "";
                dos.ExecuteCMDWithInputStream(Application.StartupPath + @"\python", py_get_limit + " " + _station, ref error, ref received);
                if (!String.IsNullOrEmpty(error))
                {
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
            finally
            {

            }
            return false;
        }

        private void checkDebug()
        {
            try
            {
                if (sdebug.Contains("1"))
                {
                    DebugProgram = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Check SFIS IP Exception : " + ex.Message);
                Environment.Exit(0);
            }
        }

        private void InitialLimit(string path)
        {
            try
            {
                if (!File.Exists(path))
                {
                    MessageBox.Show("Don't have " + path);
                    Environment.Exit(0);
                }

                using (StreamReader r = new StreamReader(path))
                {
                    string json = r.ReadToEnd();
                    limits = JsonConvert.DeserializeObject<Limits>(json);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Init Limit Exception : " + ex.Message);
                Environment.Exit(0);
            }
        }

        private void WriteToFile(string file, string message, bool append)
        {
            try
            {
                if (!Directory.Exists(Path.GetDirectoryName(file)))
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(file));
                }
                if (!message.EndsWith("\r\n"))
                {
                    message += "\r\n";
                }
                if (append)
                {
                    File.AppendAllText(file, message, Encoding.UTF8);
                }
                else
                {

                    File.WriteAllText(file, message, Encoding.UTF8);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("[ERR] Write exception:" + ex.Message);
            }
        }
        public string SendToSFCS(string url, string message)
        {
            string rs = "";
            try
            {
                WriteToFile(sfis_log_path + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".txt", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " : UI=>SFIS : " + message, true);

                HttpWebRequest request = (HttpWebRequest)WebRequest.Create(url);
                request.Method = "POST";
                request.ContentType = "application/json; charset=utf-8";
                request.Accept = "application/json";

                using (var streamWriter = new StreamWriter(request.GetRequestStream()))
                {
                    streamWriter.Write(message);
                    streamWriter.Flush();
                    streamWriter.Close();
                }

                HttpWebResponse httpResponse = (HttpWebResponse)request.GetResponse();
                using (var reader = new StreamReader(httpResponse.GetResponseStream()))
                {
                    rs = reader.ReadToEnd();
                    reader.Close();
                }
            }
            catch (Exception ex)
            {
                rs = "Exception : " + ex.Message;
            }
            finally
            {
                WriteToFile(sfis_log_path + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".txt", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " : SFIS=>UI : " + rs, true);
            }

            return rs;
        }

        private bool GenerateIQScript(ref string error)
        {
            try
            {
                error = "";
                bool BLE = false;
                bool WiFi = false;
                string[] files = Directory.GetFiles("IQ\\");
                foreach (string file in files)
                {
                    if (file.Contains("BLE") && file.Contains("1A"))
                    {
                        BLE = GenerateBLEScript(file);
                    }
                    else if (file.Contains("WiFi") && file.Contains("1A"))
                    {
                        WiFi = GenerateWiFiScript(file);
                    }

                    if (BLE && WiFi)
                    {
                        break;
                    }
                }

                if (!BLE || !WiFi)
                {
                    error = "BLE or WiFi Script not exists !";
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        private bool GenerateBLEScript(string file)
        {
            try
            {
                StringBuilder builder = new StringBuilder();
                StreamReader reader = new StreamReader(file);
                string line = "";
                int appID = BlePort.IndexOf(IQ_Port);

                while ((line = reader.ReadLine()) != null)
                {
                    if (line.Contains(">APP_ID [Integer]  = "))
                    {
                        string replace = line.Substring(line.IndexOf("= ") + 2).Trim();
                        line = line.Replace(replace, (appID + 1).ToString());
                    }
                    else if (line.Contains(">IQTESTER_MODULE_01 [String]  = "))
                    {
                        string replace = line.Substring(line.IndexOf(":") + 1).Trim();
                        if (appID % 2 == 0)
                        {
                            line = line.Replace(replace, "A");
                        }
                        else
                        {
                            line = line.Replace(replace, "B");
                        }
                    }
                    else if (line.Contains(">VSA_PORT [Integer]  = "))
                    {
                        string replace = line.Substring(line.IndexOf("= ") + 1).Trim();
                        string num = (appID / 2 + 2).ToString();
                        line = line.Replace(replace, num);
                    }
                    else if (line.Contains(">VSG_PORT [Integer]  = "))
                    {
                        string replace = line.Substring(line.IndexOf("= ") + 1).Trim();
                        string num = (appID / 2 + 2).ToString();
                        line = line.Replace(replace, num);
                    }
                    else if (line.Contains(">RX_PATH_LOSS_FILE [String]") || line.Contains(">TX_PATH_LOSS_FILE [String]"))
                    {
                        PathLossBLEFileName = line.Substring(line.IndexOf("=") + 1).Trim();
                    }

                    builder.AppendLine(line + "\n");
                }

                File.WriteAllText(BLE_Testplan, builder.ToString());
                File.Copy("BLE_Script.txt", IQ_BLE_Path + "\\" + BLE_Testplan, true);

                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n" + ex.StackTrace);
                return false;
            }
        }
        private bool GenerateWiFiScript(string file)
        {
            try
            {
                StringBuilder builder = new StringBuilder();
                StreamReader reader = new StreamReader(file);
                string line = "";
                int appID = WifiPort.IndexOf("RF" + IQ_Port);

                while ((line = reader.ReadLine()) != null)
                {
                    if (line.Contains("_PORT [Double]  =") && line.Contains(">ANT"))
                    {
                        string replace = line.Substring(line.IndexOf("= ") + 2).Trim();
                        line = line.Replace(replace, WifiPort[appID]);
                    }
                    else if (line.Contains("_PORT [String]  =") && line.Contains(">ANT"))
                    {
                        string replace = line.Substring(line.IndexOf("= ") + 2).Trim();
                        line = line.Replace(replace, WifiPort[appID]);
                    }
                    else if (line.Contains(">APP_ID [Integer]  = "))
                    {
                        string replace = line.Substring(line.IndexOf("= ") + 2).Trim();
                        line = line.Replace(replace, (appID + 1).ToString());
                    }
                    else if (line.Contains(">IQTESTER_MODULE_01 [String]  = "))
                    {
                        string replace = line.Substring(line.IndexOf(":") + 1).Trim();
                        if (appID % 2 == 0)
                        {
                            line = line.Replace(replace, "A");
                        }
                        else
                        {
                            line = line.Replace(replace, "B");
                        }
                    }
                    else if (line.Contains(">RX_PATH_LOSS_FILE [String]") || line.Contains(">TX_PATH_LOSS_FILE [String]"))
                    {
                        PathLossWifiFileName = line.Substring(line.IndexOf("=") + 1).Trim();
                    }

                    builder.AppendLine(line + "\n");
                }

                File.WriteAllText(Wifi_TestPlan, builder.ToString());
                File.Copy(Wifi_TestPlan, IQ_Wifi_Path + "\\" + Wifi_TestPlan, true);
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n" + ex.StackTrace);
                return false;
            }
        }
        private bool ReadIQConfig()
        {
            try
            {
                string[] lines = File.ReadAllLines("IQConfig.csv");
                foreach (string line in lines)
                {
                    if (line.Contains(PC_NAME))
                    {
                        string[] parts = line.Split(',');
                        IQ_Port = parts[1];
                        IQ_SN = parts[2];
                        IQ_model = parts[3];
                        break;
                    }

                }
                return true;
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                return false;
            }
        }

        private void ReadGolden()
        {
            try
            {
                if (!File.Exists("Golden.txt"))
                {
                    return;
                }
                string[] contents = File.ReadAllLines("Golden.txt");
                foreach (string line in contents)
                {
                    if (line.Contains(","))
                    {
                        Golden g = new Golden();
                        string[] parts = line.Trim().Split(',');
                        if (parts.Length == 2)
                        {
                            g.mblsn = parts[0].Trim();
                            g.mac = parts[1].Trim();
                        }
                        else if (parts.Length == 3)
                        {
                            g.mblsn = parts[1].Trim();
                            g.sn = parts[0].Trim();
                            g.mac = parts[2].Trim();
                        }

                        GoldenList.Add(g.mblsn, g);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Read Golden.txt Fail !\r\n" + ex.Message);
            }
        }

        private void ReadCSV_Template()
        {
            try
            {
                if (!File.Exists("CSV_Template.txt"))
                {
                    MessageBox.Show("CSV_Template.txt not exists !\r\nKhông có file CSV_Template.txt !");
                    Environment.Exit(0);
                }

                string[] contents = File.ReadAllLines("CSV_Template.txt");
                foreach (string line in contents)
                {
                    if (string.IsNullOrEmpty(line))
                    {
                        continue;
                    }
                    if (line.Contains("Version"))
                    {
                        csv_ver = line.Substring(line.IndexOf("=") + 1);
                    }
                    else
                    {
                        CSV.Add(line.Trim(), "");
                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Read CSV_Template.txt Fail !\r\n" + ex.Message);
                Environment.Exit(0);
            }
        }

        private void ReadErrorCode()
        {
            string current_key = "";
            try
            {
                if (!File.Exists("Error_Code.txt"))
                {
                    MessageBox.Show("Error_Code.txt not exists !\r\nKhông có file Error_Code.txt !");
                    Environment.Exit(0);
                }

                string[] contents = File.ReadAllLines("Error_Code.txt");
                foreach (string line in contents)
                {
                    if (string.IsNullOrEmpty(line))
                    {
                        continue;
                    }
                    if (line.Contains(","))
                    {
                        current_key = line;
                        ErrorCodeList.Add(line.Trim().Split(',')[1], line.Trim().Split(',')[0]);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Read Error_Code.txt Fail !\r\n" + ex.Message + "\r\n" + current_key);
                Environment.Exit(0);
            }
        }

        private void ReadAmbitConfig()
        {
            try
            {
                using (StreamReader r = new StreamReader("AmbitConfig.txt"))
                {
                    string json = r.ReadToEnd();
                    ListItems = JsonConvert.DeserializeObject<List<ItemInfo>>(json);

                    for (int i = ListItems.Count - 1; i >= 0; i--)
                    {
                        if (ListItems[i].Flag == 0)
                        {
                            ListItems.RemoveAt(i);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Read AmbitConfig Exception : " + ex.Message);
                Environment.Exit(0);
            }

        }

        private void ChangeTestMode(TestMode mode)
        {
            if (mode == TestMode.Debug)
            {
                btnTestMode.Text = "Debug";
                testmode = TestMode.Debug;
                btnTestMode.BackColor = Color.Tomato;
                btnTestMode.ForeColor = Color.Black;
                btnTest.Enabled = true;
            }
            else
            {
                btnTestMode.Text = config_testmode.ToString();
                testmode = config_testmode;
                btnTestMode.BackColor = Color.Lime;
                btnTestMode.ForeColor = Color.Black;
                btnTest.Enabled = false;
            }
        }

        private void ChangeSFCSMode(SFCS_mode mode)
        {
            if (mode == SFCS_mode.ON)
            {
                btnSFCS.Text = "SFCS ON";
                SFCSmode = SFCS_mode.ON;
                btnSFCS.BackColor = Color.Lime;
                btnTestMode.ForeColor = Color.Black;
            }
            else
            {
                btnSFCS.Text = "SFCS OFF";
                SFCSmode = SFCS_mode.OFF;
                btnSFCS.BackColor = Color.Tomato;
                btnTestMode.ForeColor = Color.Black;
            }
        }

        delegate void dChangeStatus(Status status);
        private void ChangeStatus(Status status)
        {
            if (this.InvokeRequired)
            {
                dChangeStatus d = new dChangeStatus(ChangeStatus);
                this.Invoke(d, new object[] { status });
            }
            else
            {
                switch (status)
                {
                    case Status.READY:
                        _status = Status.READY;
                        lblStatus.Text = status.ToString();
                        lblStatus.BackColor = Color.SkyBlue;
                        lblStatus.ForeColor = Color.White;
                        break;
                    case Status.TESTING:
                        _status = Status.TESTING;
                        lblStatus.Text = status.ToString();
                        lblStatus.BackColor = Color.Yellow;
                        lblStatus.ForeColor = Color.Black;
                        testTime = 0;
                        testTimer.Enabled = true;
                        start_time = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                        //if (NSCAN_Flag == "1" && _station != "MBLT")
                        //{
                        //    string cmd = HexToStr(ns_stop.Trim());
                        //    sendSerailPortData(cmd);
                        //}
                        break;
                    case Status.FAIL:
                        _status = Status.FAIL;
                        lblStatus.Text = status.ToString();
                        lblStatus.BackColor = Color.Red;
                        lblStatus.ForeColor = Color.Yellow;
                        lblErrorCode.Text = error_code + " : " + error_description;
                        testTimer.Enabled = false;
                        //if (NSCAN_Flag == "1" && _station != "MBLT")
                        //{
                        //    string cmd = HexToStr(ns_start.Trim());
                        //    sendSerailPortData(cmd);
                        //}
                        break;
                    case Status.PASS:
                        _status = Status.PASS;
                        lblStatus.Text = status.ToString();
                        lblStatus.BackColor = Color.Lime;
                        lblStatus.ForeColor = Color.Blue;
                        testTimer.Enabled = false;
                        //if (NSCAN_Flag == "1" && _station != "MBLT")
                        //{
                        //    string cmd = HexToStr(ns_start.Trim());
                        //    sendSerailPortData(cmd);
                        //}
                        break;
                    case Status.WARNING:
                        _status = Status.WARNING;
                        lblStatus.Text = status.ToString();
                        lblStatus.BackColor = Color.LightSalmon;
                        lblStatus.ForeColor = Color.Yellow;
                        lblErrorCode.Text = swarning;
                        break;
                }
            }
        }


        private void WaitDUT()
        {
            while (true)
            {
                if (SFCSmode == SFCS_mode.ON)
                {
                    if (_status != Status.TESTING)
                    {
                        Thread.Sleep(300);
                        //string received = fix.ReceiveDataFromRS232();
                        string received = "";
                        string error = "";
                        try
                        {
                            fix.Close();
                            Thread.Sleep(300);
                            if (!fix.Open(Fix_COM, Fix_Baudrate, ref error))
                            {
                                AddLog("Open Fixture Fail !!\r\n" + error);
                            }
                        }
                        catch (Exception ex)
                        {
                            AddLog("Close/Open fix have exception : " + ex.Message);
                        }
                        AddLog("AT+READ_DUT%", LogType.FIXTURE);
                        if (fix.SendAndCheck("AT+READ_DUT%", AutoScan_Signal, ref received, ref error, 2, 0))
                        {
                            AddLog(received, LogType.FIXTURE);
                            objAutoScan.Scan();
                            Thread.Sleep(1500);
                            AddLog("Scan content : " + objAutoScan.scan_content);
                            if (string.IsNullOrEmpty(objAutoScan.scan_content))
                            {
                                continue;
                            }
                            else
                            {
                                CheckInput(objAutoScan.scan_content.Trim());
                            }
                        }
                        else
                        {
                            AddLog(received, LogType.FIXTURE);
                            Thread.Sleep(4000);
                        }
                        Thread.Sleep(1000);
                    }
                }
            }
        }
        private void CPU_Temperature_monitor()
        {
            while (true)
            {
                Thread.Sleep(2000);

                if (!IsProcessRunning("CPU_Temperature"))
                {
                    Process.Start(@".\CPU_Temperature.exe");
                }
            }
        }
        private void WaitDUT2()
        {
            while (true)
            {
                if (SFCSmode == SFCS_mode.ON)
                {
                    if (_status != Status.TESTING)
                    {
                        if (!string.IsNullOrEmpty(ns_datare.Trim()))
                        {
                            AddLog("Scan data : " + ns_datare);
                            if (ns_datare.Trim().Length < 6)
                            {
                                ns_datare = "";
                                Thread.Sleep(300);
                                continue;
                            }
                            CheckInput(ns_datare.Trim());
                            ns_datare = "";
                            Thread.Sleep(1000);
                        }
                        Thread.Sleep(2000);
                    }
                }
                else
                {
                    if (chboffscan.Checked)
                    {
                        if (_status != Status.TESTING)
                        {
                            if (!string.IsNullOrEmpty(ns_datare.Trim()))
                            {
                                AddLog("Scan data : " + ns_datare);
                                if (ns_datare.Trim().Length < 6)
                                {
                                    ns_datare = "";
                                    Thread.Sleep(300);
                                    continue;
                                }
                                CheckInput(ns_datare.Trim());
                                ns_datare = "";
                                Thread.Sleep(1000);
                            }
                            Thread.Sleep(2000);
                        }
                    }
                }    
            }
        }
        private void btnSFCS_Click(object sender, EventArgs e)
        {
            if (SFCSmode == SFCS_mode.ON)
            {
                //try
                //{
                //    fix.Close();
                //    if (NSCAN_Flag == "1" && _station != "MBLT")
                //    {
                //        string cmd = HexToStr(ns_stop.Trim());
                //        sendSerailPortData(cmd);
                //        AddLog(cmd);
                //    }
                //}
                //catch { }
                if (!string.IsNullOrEmpty(ns_datare))
                {
                    ns_datare = "";
                }
                AddLog("Change mode: SFCS mode - OFF");
                ChangeSFCSMode(SFCS_mode.OFF);
                ChangeTestMode(TestMode.Debug);
            }
            else
            {
                //if (AutoScan_Flag == "1" && _station == "MBLT")
                //{
                //    string error = "";
                //    if (!fix.Open(Fix_COM, Fix_Baudrate, ref error))
                //    {
                //        MessageBox.Show("Open Fixture Fail !!\r\n" + error);
                //        Environment.Exit(0);
                //    }
                //}
                //if (NSCAN_Flag == "1" && _station != "MBLT")
                //{
                //    string cmd = HexToStr(ns_start.Trim());
                //    sendSerailPortData(cmd);
                //    AddLog(cmd);
                //}
                if (!string.IsNullOrEmpty(ns_datare))
                {
                    ns_datare = "";
                }
                AddLog("Change mode: SFCS mode - ON");
                ChangeSFCSMode(SFCS_mode.ON);
                ChangeTestMode(config_testmode);
            }
        }

        private void SetTime()
        {
            log_time = DateTime.Now.ToString("yyyy-MM-dd_HHmmss", CultureInfo.InvariantCulture);
        }
        private string ftpServerIP = IO_ini.ReadIniFile("AutoDL_Setting", "Setting", "Server_IP", "");
        private string ftpUserID = "AutoDeploy";
        private string ftpPassword = "autodeploy!!";
        private FTPClient ftpClient;

        private void ConnectServer()
        {
            ftpClient = new FTPClient();
            ftpClient.RemoteHost = ftpServerIP;
            ftpClient.Connect();
            ftpClient.ConnectMode = FTPConnectMode.PASV;
            ftpClient.Login(ftpUserID, ftpPassword);
            ftpClient.TransferType = FTPTransferType.BINARY;
        }
        private string CreateMD5(string filename)
        {
            byte[] data;
            using (System.Security.Cryptography.MD5 md5 = new System.Security.Cryptography.MD5CryptoServiceProvider())
            {
                byte[] input;
                using (FileStream fileStream = File.OpenRead(filename))
                {
                    input = new byte[fileStream.Length];
                    fileStream.Position = 0L;
                    fileStream.Read(input, 0, input.Length);
                }

                data = md5.ComputeHash(input);
            }
            return ToHexa(data);
        }

        private static string ToHexa(byte[] data)
        {
            StringBuilder stringBuilder = new StringBuilder();
            for (int i = 0; i < data.Length; i++)
            {
                stringBuilder.AppendFormat("{0:X2}", data[i]);
            }
            return stringBuilder.ToString();
        }

        private bool IsProcessRunning(string processName)
        {
            Process[] processes = Process.GetProcessesByName(processName);

            return processes.Length > 0;
        }
        public string lock_status = "";
        void UpdateCableRegistryValues(string product, string station, bool isMBFT)
        {
            string registryBase = $"TPG\\{product}\\{station}";
            string[] keys = isMBFT
                ? new[]
                {
            "Power_Cable", "Ethernet_Cable",
            "Antenna1_Cable", "Antenna2_Cable", "Antenna3_Cable", "Antenna4_Cable",
            "Antenna5_Cable", "Antenna6_Cable", "Antenna7_Cable", "Antenna8_Cable",
            "Antenna9_Cable", "Antenna10_Cable", "Antenna11_Cable"
                }
                : new[]
                {
            "Power_Cable", "Ethernet_Cable"
                };

            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(registryBase))
            {
                if (key == null)
                {
                    MessageBox.Show("Không thể tạo hoặc truy cập registry.");
                    return;
                }

                foreach (var name in keys)
                {
                    string val = key.GetValue(name) as string;
                    int count = 1;
                    if (!string.IsNullOrEmpty(val) && int.TryParse(val, out int current))
                    {
                        count = current + 1;
                    }
                    key.SetValue(name, count.ToString());
                }
            }
        }
        private void StartTest()
        {
            try
            {
                if (!Environment.MachineName.ToUpper().Equals("SCAN-WIFI"))
                {
                    if (testmode == TestMode.Production || testmode == TestMode.RELIABILITY)
                    {
                        string registryPath = @"TPG\" + _Product + "\\" + _station;

                        using (RegistryKey key = Registry.CurrentUser.OpenSubKey(registryPath))
                        {
                            string value = key?.GetValue("Unlock_Status") as string;

                            if (value == "0")
                            {
                                SetLabelText(lblStatus, "Sau khi mở khóa máy cần test Debug PASS thì mới có thể tiếp tục chạy");
                                return;
                            }
                        }

                    }
                    //Check if fail 3 times will lock screen
                    //fail_count = 3;
                    if (fail_count == 3)
                    {
                        AddLog("Fail continue 3 times => lock screen");

                        string registryPath = @"TPG\" + _Product + "\\" + _station;

                        // Ghi giá trị Unlock_Status = "0" vào registry (nếu chưa có)
                        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(registryPath))
                        {
                            if (key != null)
                            {
                                key.SetValue("Unlock_Status", "0");
                            }
                        }

                        // Đọc lại giá trị
                        using (RegistryKey key = Registry.CurrentUser.OpenSubKey(registryPath))
                        {
                            string value = key?.GetValue("Unlock_Status") as string;

                            if (value == null)
                            {
                                SetLabelText(lblStatus, "Chương trình lỗi => Gọi TE-Pro");
                                return;
                            }
                        }


                        isLockScreenShowing = true;
                        lock_status = "FAIL 3 bản liên tiếp";
                        LockScreen ls = new LockScreen(this);
                        ls.FormClosed += (s, e) => isLockScreenShowing = false;
                        ls.ShowDialog();
                        fail_count = 0;
                        return;
                    }
                    //fail_fixclose_count = 2;
                    if (fail_fixclose_count == 2)
                    {
                        AddLog("Fail fix_close continue 2 times => lock screen");

                        string registryPath = @"TPG\" + _Product + "\\" + _station;

                        // Ghi giá trị Unlock_Status = "0" vào registry
                        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(registryPath))
                        {
                            if (key != null)
                            {
                                key.SetValue("Unlock_Status", "0");
                            }
                            else
                            {
                                SetLabelText(lblStatus, "Không thể tạo registry => Gọi TE-Pro");
                                return;
                            }
                        }

                        // Đọc lại giá trị Unlock_Status
                        string value = Registry.GetValue(@"HKEY_CURRENT_USER\" + registryPath, "Unlock_Status", null) as string;

                        if (value == null)
                        {
                            SetLabelText(lblStatus, "Chương trình lỗi => Gọi TE-Pro");
                            return;
                        }


                        isLockScreenShowing = true;
                        lock_status = "Fix.clsose 2 bản liên tiếp";
                        LockScreen ls = new LockScreen(this);
                        ls.FormClosed += (s, e) => isLockScreenShowing = false;
                        ls.ShowDialog();
                        fail_fixclose_count = 0;
                        return;
                    }

                    //Check Datetime : Need use UTC time zone
                    //DateTime localTime = DateTime.Now;
                    //DateTime utcTime = localTime.ToUniversalTime();
                    //DateTime currentUtcTime = DateTime.UtcNow;
                    //TimeSpan timeDifference = localTime - currentUtcTime;

                    //if (timeDifference.TotalSeconds < 0 || timeDifference.TotalSeconds > 0)
                    //{
                    //    SetLabelText(lblStatus, "Sai múi giờ, Gọi TE chỉnh lại thời gian và Autodl lại chương trình !");
                    //    return;
                    //}

                    //Compare TPG on server and local

                    if (!string.IsNullOrEmpty(ftpServerIP.Trim()) && _PN != "Golden" && _PN != "SWEEP" && _PN != "Customer" && _PN != "Validation")
                    {
                        ConnectServer();
                        string configDir = "/CONFIG/" + _Product + "/" + _PN + "/";
                        ftpClient.Get("md5.ini", configDir + "AmbitMD5.ini");
                        string svdata = File.ReadAllText(@"./md5.ini");
                        //AddLog("Md5 data:\r\n" + svdata);
                        string ServerMD5 = IO_ini.ReadIniFile("md5", _PN, _station, "-1");
                        AddLog("Server md5: " + ServerMD5);
                        if (ServerMD5 == "-1")
                        {
                            SetLabelText(lblStatus, "Get md5 sum on server error");
                            lblStatus.ForeColor = Color.Black;
                            return;
                        }
                        string LocalMD5 = CreateMD5(@".\AmbitUI.exe").ToLower();
                        AddLog("Local md5: " + LocalMD5);
                        if (!ServerMD5.Trim().Equals(LocalMD5.Trim()))
                        {
                            SetLabelText(lblStatus, "Bạn đang dùng chương trình cũ\r\nHãy Autodl lại !");
                            lblStatus.ForeColor = Color.Black;
                            return;
                        }
                    }

                    //Cable used times
                    if (_station == "MBFT")
                    {
                        UpdateCableRegistryValues(_Product, _station, true);
                    }
                    else
                    {
                        UpdateCableRegistryValues(_Product, _station, false);
                    }


                    //Check if firewall enable will be disable
                    if (!Environment.MachineName.ToUpper().Equals("MBFT-9200"))
                    {
                        INetFwPolicy2 policy2 = (INetFwPolicy2)Activator.CreateInstance(Type.GetTypeFromProgID("HNetCfg.FwPolicy2"));
                        NET_FW_PROFILE_TYPE2_ publicfw = NET_FW_PROFILE_TYPE2_.NET_FW_PROFILE2_PUBLIC;
                        NET_FW_PROFILE_TYPE2_ privatefw = NET_FW_PROFILE_TYPE2_.NET_FW_PROFILE2_PRIVATE;
                        if (policy2.get_FirewallEnabled(privatefw))
                        {
                            policy2.set_FirewallEnabled(privatefw, false);
                        }

                        if (policy2.get_FirewallEnabled(publicfw))
                        {
                            policy2.set_FirewallEnabled(publicfw, false);
                        }
                    }
                }

                //Check if no test Golden on 24h can't test
                //if (!GoldenTest)
                //{
                //    if (_station == "MBFT" || _station == "SRF")
                //    {
                //        string registryPath = @"Software\" + _Product + "\\" + _station;
                //        string now = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
                //        string golden = Registry.GetValue(@"HKEY_CURRENT_CONFIG\" + registryPath, "GoldenTest", null) as string;
                //        if (golden == null)
                //        {
                //            SetLabelText(lblStatus, "Cần test bản Golden\r\nGọi TE-Setup !!!");
                //            lblStatus.ForeColor = Color.Black;
                //            return;
                //        }
                //        // Tạo hai giá trị DateTime
                //        DateTime dateTime1 = DateTime.ParseExact(now, "yyyy/MM/dd HH:mm:ss", null);
                //        DateTime dateTime2 = DateTime.ParseExact(golden, "yyyy/MM/dd HH:mm:ss", null);

                //        // Tính hiệu của hai giá trị DateTime
                //        TimeSpan difference = dateTime1 - dateTime2;

                //        // Hiển thị số giờ
                //        double hoursDifference = difference.TotalHours;

                //        AddLog("Golden test: " + golden);
                //        AddLog("Now: " + now);
                //        AddLog("Total hour: " + Math.Round(hoursDifference, 2).ToString());
                //        if (hoursDifference > 24)
                //        {
                //            SetLabelText(lblStatus, "Quá 24h chưa test bản Golden\r\nGọi TE-Setup");
                //            lblStatus.ForeColor = Color.Black;
                //            return;
                //        }
                //        //MessageBox.Show(Math.Round(hoursDifference, 0).ToString());
                //    }
                //}

                if (_station == "MBFT" || _station == "SRF")
                {
                    dos.KillTaskProcess("notepad");
                }

                btnSFCS.Enabled = false;
                lblwaive6g.Text = "";
                retest_5gcal = false;
                retest_Xtalcal = false;
                waive_6g = false;
                parselog_error = false;

                fixture_issue = false;
                CLOSE_DOOR_FAIL = false;
                DUT_NOT_PUTIN = false;
                DOWN_FAIL = false;
                MOTOR_IN_FAIL = false;


                ResetData();
                SetTime();
                AddLog("-----------------------------------------------------------");
                AddLog("Product : " + _Product + ", Station : " + _station);
                AddLog("Fixture : " + PC_NAME);
                AddLog("Test Mode : " + testmode);
                if (GoldenTest)
                {
                    AddLog("Golden Test");
                }
                else
                {
                    AddLog("Normal Test");
                }
                AddLog("-----------------------------------------------------------");
                SetButtonEnable(btnSFCS, false);
                if (_status == Status.TESTING)
                {
                    return;
                }

                ChangeStatus(Status.TESTING);

                if (SFCSmode == SFCS_mode.ON)
                {
                    if (NSCAN_Flag == "1")
                    {
                        Thread.Sleep(1500);
                    }
                }
                if (_station == "MBLT" || _station == "MBFT")
                {
                    SetLabelText(lblSN, "SN : " + testDUT.mlbsn);
                }
                else
                {
                    SetLabelText(lblSN, "SN/MLBSN : " + testDUT.sn + " / " + testDUT.mlbsn);
                }

                Main_info += testDUT.mlbsn + ",";

                SetLabelText(lblMAC, "MAC : " + testDUT.ethernetmac);

                if (loop == "1")
                {
                    //int j = 0;
                    for (int i = 1; i <= loopCount; i++)
                    {
                        //if (error_description == "wifi_5g_xtal_cal")
                        //{
                        //    MessageBox.Show("FAIL 5G XTAL CALI");
                        //    break;
                        //}
                        ResetData();
                        SetTime();
                        ChangeStatus(Status.TESTING);
                        Test();
                        TestFinish();
                        //if (FailNoOpenFixture == "0")
                        //{
                        //    if (_station == "RTT")
                        //    {
                        //        try
                        //        {
                        //            if (SFCSmode == SFCS_mode.ON)
                        //            {
                        //                if (error_code == "AP01" || error_code == "SF01" || error_code == "SF03")
                        //                {
                        //                    string received1 = "";
                        //                    AddLog("Telnet to 192.168.1.1 send command..");
                        //                    if (!telnet.LoginTelnet("192.168.1.1", "23", "", "", "root@eero-test:/#"))
                        //                    {
                        //                        if (!telnet.LoginTelnet("192.168.1.1", "23", "", "", "root@eero-test:/#"))
                        //                        {
                        //                            AddLog("Telnet to 192.168.1.1 FAIL !!!");
                        //                            return;
                        //                        }
                        //                    }
                        //                    if (!telnet.SendAndCheck("fw_setenv bootcmd bootipq", "root@eero-test:/#", ref received1, 20))
                        //                    {
                        //                        if (!telnet.SendAndCheck("fw_setenv bootcmd bootipq", "root@eero-test:/#", ref received1, 20))
                        //                        {
                        //                            AddLog("Send command FAIL !");
                        //                            return;
                        //                        }
                        //                    }
                        //                    if (!telnet.SendAndCheck("fw_setenv bootdelay 5", "root@eero-test:/#", ref received1, 20))
                        //                    {
                        //                        if (!telnet.SendAndCheck("fw_setenv bootdelay 5", "root@eero-test:/#", ref received1, 20))
                        //                        {
                        //                            AddLog("Send command FAIL !");
                        //                            return;
                        //                        }
                        //                    }
                        //                    if (!telnet.SendAndCheck("fw_setenv revert_mode mmc", "root@eero-test:/#", ref received1, 20))
                        //                    {
                        //                        if (!telnet.SendAndCheck("fw_setenv revert_mode mmc", "root@eero-test:/#", ref received1, 20))
                        //                        {
                        //                            AddLog("Send command FAIL !");
                        //                            return;
                        //                        }
                        //                    }
                        //                    if (!telnet.SendAndCheck("fw_saveenv", "root@eero-test:/#", ref received1, 20))
                        //                    {
                        //                        if (!telnet.SendAndCheck("fw_saveenv", "root@eero-test:/#", ref received1, 20))
                        //                        {
                        //                            AddLog("Send command FAIL !");
                        //                            return;
                        //                        }
                        //                    }
                        //                }
                        //            }
                        //            string error = "";
                        //            string received = "";
                        //            if (!fix.Open("COM5", "9600", ref error))
                        //            {
                        //                AddLog("Open Fixture ( COM1 ) Fail !!\r\n" + error);
                        //                return;
                        //            }
                        //            //fix.DataReceived += Fix_DataReceived;
                        //            AddLog("OPEN", LogType.FIXTURE);
                        //            if (!fix.SendAndCheck("OPEN", "OK", ref received, ref error, 20, 1))
                        //            {
                        //                AddLog(received, LogType.FIXTURE);
                        //                return;
                        //            }
                        //            AddLog(received, LogType.FIXTURE);
                        //        }
                        //        catch (Exception ex)
                        //        {
                        //            AddLog(ex.Message);
                        //            return;
                        //        }
                        //        finally
                        //        {
                        //            fix.Close();
                        //            telnet.LogoutTelnet();
                        //        }
                        //    }
                        //    if (_station == "SRF")
                        //    {
                        //        try
                        //        {
                        //            string error = "";
                        //            string received = "";
                        //            if (!fix.Open("COM5", "115200", ref error))
                        //            {
                        //                AddLog("Open Fixture ( COM1 ) Fail !!\r\n" + error);
                        //                return;
                        //            }
                        //            //fix.DataReceived += Fix_DataReceived;
                        //            AddLog("AT+TESTEND%", LogType.FIXTURE);
                        //            if (!fix.SendAndCheck("AT+TESTEND%", "OK", ref received, ref error, 20, 1))
                        //            {
                        //                AddLog(received, LogType.FIXTURE);
                        //                return;
                        //            }
                        //            AddLog(received, LogType.FIXTURE);
                        //        }
                        //        catch (Exception ex)
                        //        {
                        //            AddLog(ex.Message);
                        //            return;
                        //        }
                        //        finally
                        //        {
                        //            fix.Close();
                        //        }
                        //    }
                        //}
                        Thread.Sleep(loopDelay * 1000);
                    }
                }
                else
                {
                    Test();
                    TestFinish();
                    //if (FailNoOpenFixture == "0")
                    //{
                    //    if (_station == "RTT")
                    //    {
                    //        try
                    //        {
                    //            if (SFCSmode == SFCS_mode.ON)
                    //            {
                    //                if (error_code == "AP01" || error_code == "SF01" || error_code == "SF03")
                    //                {
                    //                    string received1 = "";
                    //                    AddLog("Telnet to 192.168.1.1 send command..");
                    //                    if (!telnet.LoginTelnet("192.168.1.1", "23", "", "", "root@eero-test:/#"))
                    //                    {
                    //                        if (!telnet.LoginTelnet("192.168.1.1", "23", "", "", "root@eero-test:/#"))
                    //                        {
                    //                            AddLog("Telnet to 192.168.1.1 FAIL !!!");
                    //                            return;
                    //                        }
                    //                    }
                    //                    if (!telnet.SendAndCheck("fw_setenv bootcmd bootipq", "root@eero-test:/#", ref received1, 20))
                    //                    {
                    //                        if (!telnet.SendAndCheck("fw_setenv bootcmd bootipq", "root@eero-test:/#", ref received1, 20))
                    //                        {
                    //                            AddLog("Send command FAIL !");
                    //                            return;
                    //                        }
                    //                    }
                    //                    if (!telnet.SendAndCheck("fw_setenv bootdelay 5", "root@eero-test:/#", ref received1, 20))
                    //                    {
                    //                        if (!telnet.SendAndCheck("fw_setenv bootdelay 5", "root@eero-test:/#", ref received1, 20))
                    //                        {
                    //                            AddLog("Send command FAIL !");
                    //                            return;
                    //                        }
                    //                    }
                    //                    if (!telnet.SendAndCheck("fw_setenv revert_mode mmc", "root@eero-test:/#", ref received1, 20))
                    //                    {
                    //                        if (!telnet.SendAndCheck("fw_setenv revert_mode mmc", "root@eero-test:/#", ref received1, 20))
                    //                        {
                    //                            AddLog("Send command FAIL !");
                    //                            return;
                    //                        }
                    //                    }
                    //                    if (!telnet.SendAndCheck("fw_saveenv", "root@eero-test:/#", ref received1, 20))
                    //                    {
                    //                        if (!telnet.SendAndCheck("fw_saveenv", "root@eero-test:/#", ref received1, 20))
                    //                        {
                    //                            AddLog("Send command FAIL !");
                    //                            return;
                    //                        }
                    //                    }
                    //                }
                    //            }
                    //            string error = "";
                    //            string received = "";
                    //            if (!fix.Open("COM5", "9600", ref error))
                    //            {
                    //                AddLog("Open Fixture ( COM5 ) Fail !!\r\n" + error);
                    //                return;
                    //            }
                    //            //fix.DataReceived += Fix_DataReceived;
                    //            AddLog("OPEN", LogType.FIXTURE);
                    //            if (!fix.SendAndCheck("OPEN", "OK", ref received, ref error, 20, 1))
                    //            {
                    //                AddLog(received, LogType.FIXTURE);
                    //                return;
                    //            }
                    //            AddLog(received, LogType.FIXTURE);
                    //        }
                    //        catch (Exception ex)
                    //        {
                    //            AddLog(ex.Message);
                    //            return;
                    //        }
                    //        finally
                    //        {
                    //            fix.Close();
                    //            telnet.LogoutTelnet();
                    //        }
                    //    }
                    //    if (_station == "SRF")
                    //    {
                    //        try
                    //        {
                    //            if (SFCSmode == SFCS_mode.ON)
                    //            {
                    //                if (error_code == "AP01" || error_code == "SF01" || error_code == "SF03")
                    //                {
                    //                    string received1 = "";
                    //                    AddLog("Telnet to 192.168.1.1 send command..");
                    //                    if (!telnet.LoginTelnet("192.168.1.1", "23", "", "", "root@eero-test:/#"))
                    //                    {
                    //                        if (!telnet.LoginTelnet("192.168.1.1", "23", "", "", "root@eero-test:/#"))
                    //                        {
                    //                            AddLog("Telnet to 192.168.1.1 FAIL !!!");
                    //                            return;
                    //                        }
                    //                    }
                    //                    if (!telnet.SendAndCheck("uci set network.lan.ipaddr=192.168.1.1", "root@eero-test:/#", ref received1, 20))
                    //                    {
                    //                        if (!telnet.SendAndCheck("uci set network.lan.ipaddr=192.168.1.1", "root@eero-test:/#", ref received1, 20))
                    //                        {
                    //                            AddLog("Send command FAIL !");
                    //                            return;
                    //                        }
                    //                    }
                    //                    if (!telnet.SendAndCheck("uci set network.lan.netmask=255.255.255.0", "root@eero-test:/#", ref received1, 20))
                    //                    {
                    //                        if (!telnet.SendAndCheck("uci set network.lan.netmask=255.255.255.0", "root@eero-test:/#", ref received1, 20))
                    //                        {
                    //                            AddLog("Send command FAIL !");
                    //                            return;
                    //                        }
                    //                    }
                    //                    if (!telnet.SendAndCheck("uci commit network", "root@eero-test:/#", ref received1, 20))
                    //                    {
                    //                        if (!telnet.SendAndCheck("uci commit network", "root@eero-test:/#", ref received1, 20))
                    //                        {
                    //                            AddLog("Send command FAIL !");
                    //                            return;
                    //                        }
                    //                    }
                    //                    Thread.Sleep(3000);
                    //                    if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref received1, 2))
                    //                    {
                    //                    }
                    //                }
                    //            }

                    //            string error = "";
                    //            string received = "";
                    //            if (!fix.Open("COM5", "115200", ref error))
                    //            {
                    //                AddLog("Open Fixture ( COM5 ) Fail !!\r\n" + error);
                    //                return;
                    //            }
                    //            //fix.DataReceived += Fix_DataReceived;
                    //            AddLog("AT+TESTEND%", LogType.FIXTURE);
                    //            if (!fix.SendAndCheck("AT+TESTEND%", "OK", ref received, ref error, 20, 1))
                    //            {
                    //                AddLog(received, LogType.FIXTURE);
                    //                return;
                    //            }
                    //            AddLog(received, LogType.FIXTURE);
                    //        }
                    //        catch (Exception ex)
                    //        {
                    //            AddLog(ex.Message);
                    //            return;
                    //        }
                    //        finally
                    //        {
                    //            fix.Close();
                    //        }
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
                ChangeStatus(Status.FAIL);
            }
            finally
            {
                SetButtonEnable(btnSFCS, true);
                if (testmode == TestMode.Debug)
                {
                    SetButtonEnable(btnTest, true);
                }
                if (_PN == "Golden" && GoldenTest)
                {
                    SetButtonEnable(btnTest, false);
                }
                testDUT = new DUT();
                SetTime();
                if (AutoScan_Flag == "1")
                {
                    Thread.Sleep(5000);
                }
            }
        }
        private void Test()
        {
            try
            {
                InitProgressBar(ListItems.Count);

                for (int i = 0; i < ListItems.Count; i++)
                {
                    if ((CheckGoNoGo() && ListItems[i].Flag == 1) || (ListItems[i].Flag == 5))
                    {
                        ItemTestTime = 0;
                        CurrentItem = ListItems[i].ItemName;
                        SetLabelText(lblTestIem, (i + 1) + "." + ListItems[i].ItemName);
                        AddLog("ITEM = ID[" + (i + 1) + "] NAME[" + ListItems[i].ItemName + "]");
                        AddLog("Function Name : " + ListItems[i].ItemDes);
                        Stopwatch stopwatch = new Stopwatch();
                        stopwatch.Start();
                        StartItemTimer();
                        _formDetail.AddItem(i + 1, ListItems[i].ItemName);
                        for (int r = 0; r <= ListItems[i].RetryValue; r++)
                        {
                            if (r > 0)
                            {
                                AddLog("==> Start Retry " + r);
                                ResetError();
                                ListItems[i].TestValue = "";
                            }
                            ListItems[i].StartTime = DateTime.Now;
                            ListItems[i].TestResult = TestFunction(i, r);
                            if (ListItems[i].TestResult)
                            {
                                break;
                            }
                        }
                        if (!ListItems[i].TestResult)
                        {
                            fail_value = ListItems[i].TestValue;
                        }
                        if (ListItems[i].ItemName.Contains("6615_tx"))
                        {
                            if (!ListItems[i].TestResult)
                            {
                                lbl6gtx.Text = ListItems[i].TestValue;
                                lbl6gtx.ForeColor = Color.Red;
                            }
                            else
                            {
                                lbl6gtx.Text = ListItems[i].TestValue;
                                lbl6gtx.ForeColor = Color.Green;
                            }
                        }
                        if (ListItems[i].ItemName.Contains("6615_rx"))
                        {
                            if (!ListItems[i].TestResult)
                            {
                                lbl6grx.Text = ListItems[i].TestValue;
                                lbl6grx.ForeColor = Color.Red;
                            }
                            else
                            {
                                lbl6grx.Text = ListItems[i].TestValue;
                                lbl6grx.ForeColor = Color.Green;
                            }
                        }
                        if (ListItems[i].ItemName.Contains("5500_tx"))
                        {
                            if (!ListItems[i].TestResult)
                            {
                                lbl5gtx.Text = ListItems[i].TestValue;
                                lbl5gtx.ForeColor = Color.Red;
                            }
                            else
                            {
                                lbl5gtx.Text = ListItems[i].TestValue;
                                lbl5gtx.ForeColor = Color.Green;
                            }
                        }
                        if (ListItems[i].ItemName.Contains("5500_rx"))
                        {
                            if (!ListItems[i].TestResult)
                            {
                                lbl5grx.Text = ListItems[i].TestValue;
                                lbl5grx.ForeColor = Color.Red;
                            }
                            else
                            {
                                lbl5grx.Text = ListItems[i].TestValue;
                                lbl5grx.ForeColor = Color.Green;
                            }
                        }
                        if (ListItems[i].ItemName.Contains("2437_tx"))
                        {
                            if (!ListItems[i].TestResult)
                            {
                                lbl2gtx.Text = ListItems[i].TestValue;
                                lbl2gtx.ForeColor = Color.Red;
                            }
                            else
                            {
                                lbl2gtx.Text = ListItems[i].TestValue;
                                lbl2gtx.ForeColor = Color.Green;
                            }
                        }
                        if (ListItems[i].ItemName.Contains("2437_rx"))
                        {
                            if (!ListItems[i].TestResult)
                            {
                                lbl2grx.Text = ListItems[i].TestValue;
                                lbl2grx.ForeColor = Color.Red;
                            }
                            else
                            {
                                lbl2grx.Text = ListItems[i].TestValue;
                                lbl2grx.ForeColor = Color.Green;
                            }
                        }
                        StopItemTimer();
                        stopwatch.Stop();
                        TimeSpan ts = stopwatch.Elapsed;
                        ListItems[i].test_time = string.Format("{0:N3}", ts.TotalSeconds);
                        _formDetail.UpdateResult(ListItems[i].ItemName, ListItems[i].TestResult, ListItems[i].test_time);
                        AddLog("Test Time : " + ListItems[i].test_time + "\r\n");
                        AddLog("-----------------------------------------------------------");
                        AddToAPI(i);
                        UpdateProgressBar();
                    }
                }
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
                ChangeStatus(Status.FAIL);
            }
            finally
            {
                SetButtonEnable(btnSFCS, true);
                if (testmode == TestMode.Debug)
                {
                    SetButtonEnable(btnTest, true);
                }
                //testDUT = new DUT();
            }
        }

        public void TestDebug(List<int> array)
        {
            try
            {
                ChangeSFCSMode(SFCS_mode.OFF);
                ChangeTestMode(TestMode.Debug);
                SetTime();
                AddLog("Product : " + _Product + ", Station : " + _station);
                AddLog("Test Mode : " + testmode);
                AddLog("-----------------------------------------------------------");

                SetButtonEnable(btnSFCS, false);
                if (_status == Status.TESTING)
                {
                    return;
                }

                for (int i = 0; i < ListItems.Count; i++)
                {
                    if (array.Contains(i))
                    {
                        ItemTestTime = 0;
                        CurrentItem = ListItems[i].ItemName;
                        _formDetail.UpdateStatus(ListItems[i].ItemName, "Testing");
                        AddLog("ITEM = ID[" + (i + 1) + "] NAME[" + ListItems[i].ItemName + "]");
                        AddLog("Function Name : " + ListItems[i].ItemDes);
                        Stopwatch stopwatch = new Stopwatch();
                        stopwatch.Start();
                        StartItemTimer();
                        for (int r = 0; r <= ListItems[i].RetryValue; r++)
                        {
                            if (r > 0)
                            {
                                AddLog("==> Start Retry " + r);
                                ResetError();
                                ListItems[i].TestValue = "";
                            }
                            ListItems[i].StartTime = DateTime.Now;
                            ListItems[i].TestResult = TestFunction(i, r);
                            if (ListItems[i].TestResult)
                            {
                                break;
                            }
                        }
                        StopItemTimer();
                        stopwatch.Stop();
                        TimeSpan ts = stopwatch.Elapsed;
                        ListItems[i].test_time = string.Format("{0:N3}", ts.TotalSeconds);
                        _formDetail.UpdateResult(ListItems[i].ItemName, ListItems[i].TestResult, ListItems[i].test_time);
                        AddLog("-----------------------------------------------------------");
                    }
                }
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
            finally
            {
                SetButtonEnable(btnSFCS, true);
                if (testmode == TestMode.Debug)
                {
                    SetButtonEnable(btnTest, true);
                }
                testDUT = new DUT();
                SetTime();
            }
        }
        private void AddToAPI(int i)
        {
            if (!string.IsNullOrEmpty(ListItems[i].API_NAME.Trim()) && !ListItems[i].API_NAME.Contains(","))
            {
                AddToEeroAPI(ListItems[i].API_NAME, ListItems[i].TestResult, ListItems[i].TestValue, i, true);
            }
            else if (limits.limits.ContainsKey(ListItems[i].ItemName))
            {
                AddToEeroAPI(ListItems[i].ItemName, ListItems[i].TestResult, ListItems[i].TestValue, i, true);
            }
            else
            {
                if (!ListItems[i].TestResult && !string.IsNullOrEmpty(ListItems[i].API_NAME))
                {
                    if (!ListItems[i].API_NAME.Contains(","))
                    {
                        AddToEeroAPI(ListItems[i].API_NAME, ListItems[i].TestResult, ListItems[i].TestValue, i, true);
                    }
                    else if (string.IsNullOrEmpty(customer_error_code))
                    {
                        AddToEeroAPI(ListItems[i].API_NAME.Split(',')[0], ListItems[i].TestResult, ListItems[i].TestValue, i, true);
                    }
                }
            }
        }

        private delegate void dUpdateItemTimer();
        private void StartItemTimer()
        {
            if (this.InvokeRequired)
            {
                dUpdateItemTimer d = new dUpdateItemTimer(StartItemTimer);
                this.Invoke(d);
            }
            else
            {
                ItemTimer.Enabled = true;
                ItemTimer.Start();
            }
        }

        private delegate void dUpdateProgressBar();
        private void UpdateProgressBar()
        {
            if (this.InvokeRequired)
            {
                dUpdateProgressBar d = new dUpdateProgressBar(UpdateProgressBar);
                this.Invoke(d);
            }
            else
            {
                progressBar1.PerformStep();
            }
        }

        private delegate void dInitProgressBar(int max);
        private void InitProgressBar(int max)
        {
            if (this.InvokeRequired)
            {
                dInitProgressBar d = new dInitProgressBar(InitProgressBar);
                this.Invoke(d, new object[] { max });
            }
            else
            {
                progressBar1.Maximum = max;
                progressBar1.Minimum = 0;
                progressBar1.Value = 0;
                progressBar1.Step = 1;
            }
        }
        private void StopItemTimer()
        {
            if (this.InvokeRequired)
            {
                dUpdateItemTimer d = new dUpdateItemTimer(StopItemTimer);
                this.Invoke(d);
            }
            else
            {
                ItemTimer.Stop();
                ItemTimer.Enabled = false;
            }
        }

        delegate void dSetButtonEnable(Button bt, bool anable);
        private void SetButtonEnable(Button bt, bool enable)
        {
            if (bt.InvokeRequired)
            {
                dSetButtonEnable d = new dSetButtonEnable(SetButtonEnable);
                bt.Invoke(d, new object[] { bt, enable });
            }
            else
            {
                bt.Enabled = enable;
            }
        }

        private void ResetData()
        {
            ResetError();
            DeleteOldLog(current_directory + @"\python\log\");
            IQLog.Clear();
            IQFailKey = "";
            IQEndItem = "";
            BLE_Log = "";
            WIFI_Log = "";
            Cali_Log = "";
            Main_info = "";
            Detail_info = "Still not config";
            Error_info = "";
            CycleTime = 0;
            t_cpu_0 = 0;
            t_cpu_3 = 0;
            t_5g_0 = 0;
            t_5g_3 = 0;
            t_6g_0 = 0;
            t_6g_3 = 0;
            t_eth_0 = 0;
            t_eth_3 = 0;

            lbl6gtx.Text = "";
            lbl6grx.Text = "";
            lbl5gtx.Text = "";
            lbl5grx.Text = "";
            lbl2gtx.Text = "";
            lbl2grx.Text = "";

            test_items_json.Clear();
            ResetCSV();
            test_items_json = new Dictionary<string, API_TestItem>();
            foreach (ItemInfo i in ListItems)
            {
                i.TestResult = true;
                i.TestValue = "";
                i.test_time = "";
            }
            _formDetail.Clear();
            CurrentItem = "";
            LogAPIPath = "";
            SetLabelText(lblErrorCode, "");
        }

        private void ResetError()
        {
            error_code = "";
            error_description = "";
            customer_error_code = "";
            customer_error_des = "";
        }
        public void SetErrorCode(string error_des)
        {
            if (!ErrorCodeList.ContainsKey(error_des))
            {
                if (_PN.ToLower() == "golden" || _PN.ToLower().Contains("customer") || _PN.ToLower().Contains("loop") || _PN.ToLower().Contains("sweep") || _PN.ToLower().Contains("validation"))
                {
                    error_code = "UNKNOW";
                    error_description = error_des;
                }
                else
                {
                    AddLog("Don't have error code of \"" + error_des + "\"");
                    MessageBox.Show("Don't have error code of \"" + error_des + "\"");
                    Environment.Exit(0);
                }
            }
            else
            {
                error_code = ErrorCodeList[error_des];
                error_description = error_des;
            }
        }
        private void BackupLocalLog(string from, string to)
        {
            try
            {
                if (!Directory.Exists(Path.GetDirectoryName(to)))
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(to));
                }

                File.Move(from, to);
                AddLog("Backup local log done..");
            }
            catch (Exception ex)
            {
                AddLog("BackupLocalLog Exception : " + ex.Message + " ===> " + ex.StackTrace);
            }
        }
        private double CycleTime = 0;
        private string cal_2g_new = "";
        private string cal_5g_new = "";
        private string cal_6g_new = "";

        private void SummaryLog()
        {
            try
            {
                CycleTime = 0;
                AddLog(".                     SUMMARY");
                int index = 0;
                bool fail = false;
                foreach (ItemInfo i in ListItems)
                {
                    if (string.IsNullOrEmpty(i.ItemName))
                    {
                        break;
                    }
                    index++;
                    if (!fail || i.Flag == 5)
                    {
                        string rs = i.TestResult ? "PASS" : "FAIL";
                        if (index < 10)
                        {
                            AddLog(index + ". " + i.ItemName.PadRight(35, ' ') + rs.PadRight(10, ' ') + i.test_time);
                        }
                        else
                        {
                            AddLog(index + ". " + i.ItemName.PadRight(34, ' ') + rs.PadRight(10, ' ') + i.test_time);
                        }
                    }
                    if (!i.TestResult)
                    {
                        fail = true;
                    }
                    CycleTime += Convert.ToDouble(i.test_time.Trim());
                }

                AddLog("-----------------------------------------------------------");
                AddLog("CYCLE TIME : " + CycleTime);
            }
            catch { }
        }
        private void TestFinish()
        {
            try
            {
                bool test_result = CheckGoNoGo();
                bool sfis_result = true;
                btnSFCS.Enabled = true;

                SummaryLog();
                GenerateEeroAPI(ref LogAPIPath);
                GenerateLogTxt();
                if (_station == "MBFT" || _station == "SRF")
                {
                    ZipIQLog();
                }
                AddLog("SFIS Mode : " + SFCSmode.ToString());

                if (CLOSE_DOOR_FAIL)
                {
                    error_code = "FIX_CLOSE";
                    error_description = "CLOSE_DOOR_FAIL";
                }
                if (DOWN_FAIL)
                {
                    error_code = "FIX_CLOSE";
                    error_description = "DOWN_FAIL";
                }
                if (MOTOR_IN_FAIL)
                {
                    error_code = "FIX_CLOSE";
                    error_description = "MOTOR_IN_FAIL";
                }
                if (DUT_NOT_PUTIN)
                {
                    error_code = "FIX_CLOSE";
                    error_description = "DUT_NOT_PUT_IN";
                }
                if (parselog_error)
                {
                    error_code = "PARSE_LOG";
                    error_description = "Parse IQ log Error";
                }

                Random rd = new Random();
                int rd_result = 0;
                if (!test_result && fixture_issue)
                {
                    AddLog("Fixture issue, no need send to system.");
                }
                else
                {
                    if (SFCSmode == SFCS_mode.ON)
                    {
                        if (_SendAPI == 1)
                        {
                            //if (customer_error_code == "FIX.CLOSE" || customer_error_code == "DUT.PING")
                            //{
                            //    double randomValue = rd.NextDouble();

                            //    if (randomValue < 0.8)
                            //    {
                            //        rd_result = 0; // 80% chance for 0
                            //    }
                            //    else
                            //    {
                            //        rd_result = 1; // 20% chance for 1
                            //    }
                            //    AddLog("Send: " + rd_result.ToString());

                            //    if (rd_result == 1)
                            //    {
                            //        if (UploadEeroAPI())
                            //        {
                            //            #region SendtoSFIS
                            //            if (!GoldenTest)
                            //            {
                            //                JObject send_sfis = new JObject();
                            //                string[] send = ui_to_sfis.Trim().Split(',');
                            //                foreach (string s in send)
                            //                {
                            //                    switch (s)
                            //                    {
                            //                        case "MLBSN":
                            //                            send_sfis.Add("MLBSN", testDUT.mlbsn);
                            //                            break;
                            //                        case "SN":
                            //                            send_sfis.Add("SN", testDUT.mlbsn);
                            //                            break;
                            //                        case "PCNAME":
                            //                            send_sfis.Add("PCNAME", PC_NAME);
                            //                            break;
                            //                        case "SOFTVER":
                            //                            send_sfis.Add("SOFTVER", testDUT.ver);
                            //                            break;
                            //                        case "STATUS":
                            //                            send_sfis.Add("STATUS", test_result == true ? "PASS" : "FAIL");
                            //                            break;
                            //                        case "ERRORCODE":
                            //                            send_sfis.Add("ERRORCODE", error_code);
                            //                            break;
                            //                    }
                            //                }

                            //                AddLog("UI => SFIS : " + send_sfis.ToString().Replace("\r\n", ""));
                            //                string response = SendToSFCS(sfis_final, send_sfis.ToString());
                            //                AddLog("SFIS => UI : " + response.Replace("\r\n", ""));

                            //                if (response.StartsWith("Exception : "))
                            //                {
                            //                    if (test_result)
                            //                    {
                            //                        sfis_result = false;
                            //                        error_code = "SF01";
                            //                        error_description = "Send SFIS Exception";
                            //                        ChangeStatus(Status.FAIL);
                            //                    }
                            //                }
                            //                else
                            //                {
                            //                    JObject jresponse = JObject.Parse(response);
                            //                    bool rs = jresponse.GetValue("result").ToString() == "PASS" ? true : false;
                            //                    string message = jresponse.GetValue("message").ToString();
                            //                    SetRtbText(rtbSFCS, message);
                            //                    if (!rs)
                            //                    {
                            //                        if (test_result)
                            //                        {
                            //                            sfis_result = false;
                            //                            error_code = "SF03";
                            //                            error_description = "Send SFIS Fail";
                            //                        }
                            //                    }
                            //                    else
                            //                    {
                            //                        AddLog("Send SFIS PASS !");
                            //                    }
                            //                }
                            //            }
                            //            #endregion
                            //        }
                            //        else
                            //        {
                            //            if (test_result)
                            //            {
                            //                test_result = false;
                            //                error_code = "AP01";
                            //                error_description = "Upload EERO API Fail";
                            //            }
                            //        }
                            //    }
                            //}
                            //else
                            //{
                            //    if (UploadEeroAPI())
                            //    {
                            //        #region SendtoSFIS
                            //        if (!GoldenTest)
                            //        {
                            //            JObject send_sfis = new JObject();
                            //            string[] send = ui_to_sfis.Trim().Split(',');
                            //            foreach (string s in send)
                            //            {
                            //                switch (s)
                            //                {
                            //                    case "MLBSN":
                            //                        send_sfis.Add("MLBSN", testDUT.mlbsn);
                            //                        break;
                            //                    case "SN":
                            //                        send_sfis.Add("SN", testDUT.mlbsn);
                            //                        break;
                            //                    case "PCNAME":
                            //                        send_sfis.Add("PCNAME", PC_NAME);
                            //                        break;
                            //                    case "SOFTVER":
                            //                        send_sfis.Add("SOFTVER", testDUT.ver);
                            //                        break;
                            //                    case "STATUS":
                            //                        send_sfis.Add("STATUS", test_result == true ? "PASS" : "FAIL");
                            //                        break;
                            //                    case "ERRORCODE":
                            //                        send_sfis.Add("ERRORCODE", error_code);
                            //                        break;
                            //                }
                            //            }

                            //            AddLog("UI => SFIS : " + send_sfis.ToString().Replace("\r\n", ""));
                            //            string response = SendToSFCS(sfis_final, send_sfis.ToString());
                            //            AddLog("SFIS => UI : " + response.Replace("\r\n", ""));
                            //            if (response.StartsWith("Exception : "))
                            //            {
                            //                if (test_result)
                            //                {
                            //                    sfis_result = false;
                            //                    error_code = "SF01";
                            //                    error_description = "Send SFIS Exception";
                            //                    ChangeStatus(Status.FAIL);
                            //                }
                            //            }
                            //            else
                            //            {
                            //                JObject jresponse = JObject.Parse(response);
                            //                bool rs = jresponse.GetValue("result").ToString() == "PASS" ? true : false;
                            //                string message = jresponse.GetValue("message").ToString();
                            //                SetRtbText(rtbSFCS, message);
                            //                if (!rs)
                            //                {
                            //                    if (test_result)
                            //                    {
                            //                        sfis_result = false;
                            //                        error_code = "SF03";
                            //                        error_description = "Send SFIS Fail";
                            //                    }
                            //                }
                            //                else
                            //                {
                            //                    AddLog("Send SFIS PASS !");
                            //                }
                            //            }
                            //        }
                            //        #endregion
                            //    }
                            //    else
                            //    {
                            //        if (test_result)
                            //        {
                            //            test_result = false;
                            //            error_code = "AP01";
                            //            error_description = "Upload EERO API Fail";
                            //        }
                            //    }
                            //}
                            if (UploadEeroAPI())
                            {
                                #region SendtoSFIS
                                if (!GoldenTest)
                                {
                                    JObject send_sfis = new JObject();
                                    string[] send = ui_to_sfis.Trim().Split(',');
                                    foreach (string s in send)
                                    {
                                        switch (s)
                                        {
                                            case "MLBSN":
                                                send_sfis.Add("MLBSN", testDUT.mlbsn);
                                                break;
                                            case "SN":
                                                send_sfis.Add("SN", testDUT.mlbsn);
                                                break;
                                            case "PCNAME":
                                                send_sfis.Add("PCNAME", PC_NAME);
                                                break;
                                            case "SOFTVER":
                                                send_sfis.Add("SOFTVER", testDUT.ver);
                                                break;
                                            case "STATUS":
                                                send_sfis.Add("STATUS", test_result == true ? "PASS" : "FAIL");
                                                break;
                                            case "ERRORCODE":
                                                send_sfis.Add("ERRORCODE", error_code);
                                                break;
                                        }
                                    }

                                    AddLog("UI => SFIS : " + send_sfis.ToString().Replace("\r\n", ""));
                                    string response = SendToSFCS(sfis_final, send_sfis.ToString());
                                    AddLog("SFIS => UI : " + response.Replace("\r\n", ""));
                                    if (response.StartsWith("Exception : "))
                                    {
                                        if (test_result)
                                        {
                                            sfis_result = false;
                                            error_code = "SF01";
                                            error_description = "Send SFIS Exception";
                                            ChangeStatus(Status.FAIL);
                                        }
                                    }
                                    else
                                    {
                                        JObject jresponse = JObject.Parse(response);
                                        bool rs = jresponse.GetValue("result").ToString() == "PASS" ? true : false;
                                        string message = jresponse.GetValue("message").ToString();
                                        SetRtbText(rtbSFCS, message);
                                        if (!rs)
                                        {
                                            if (test_result)
                                            {
                                                sfis_result = false;
                                                error_code = "SF03";
                                                error_description = "Send SFIS Fail";
                                            }
                                        }
                                        else
                                        {
                                            AddLog("Send SFIS PASS !");
                                        }
                                    }
                                }
                                #endregion
                            }
                            else
                            {
                                if (test_result)
                                {
                                    test_result = false;
                                    error_code = "AP01";
                                    error_description = "Upload EERO API Fail";
                                }
                            }
                        }
                        
                    }
                    else
                    {
                        if (_PN != "Golden")
                        {
                            if (_SendAPI == 1)
                            {
                                //if (customer_error_code == "FIX.CLOSE" || customer_error_code == "DUT.PING")
                                //{
                                //    double randomValue = rd.NextDouble();

                                //    if (randomValue < 0.8)
                                //    {
                                //        rd_result = 0; // 70% chance for 0
                                //    }
                                //    else
                                //    {
                                //        rd_result = 1; // 30% chance for 1
                                //    }

                                //    AddLog("Send: " + rd_result.ToString());
                                //    if (rd_result == 1)
                                //    {
                                //        if (!UploadEeroAPI())
                                //        {
                                //            if (test_result)
                                //            {
                                //                test_result = false;
                                //                error_code = "AP01";
                                //                error_description = "Upload EERO API Fail";
                                //            }
                                //        }
                                //    }
                                //}
                                //else
                                //{
                                //    if (!UploadEeroAPI())
                                //    {
                                //        if (test_result)
                                //        {
                                //            test_result = false;
                                //            error_code = "AP01";
                                //            error_description = "Upload EERO API Fail";
                                //        }
                                //    }
                                //}

                                if (!UploadEeroAPI())
                                {
                                    if (test_result)
                                    {
                                        test_result = false;
                                        error_code = "AP01";
                                        error_description = "Upload EERO API Fail";
                                    }
                                }
                            }
                        }
                    }
                }
                string final_result = "NONE";
                if (test_result && sfis_result)
                {
                    string registryPath = @"TPG\" + _Product + "\\" + _station;

                    if (_PN == "Golden" && GoldenTest)
                    {
                        if (_station == "MBFT" || _station == "SRF")
                        {
                            // Ghi giá trị vào registry
                            Registry.CurrentUser.CreateSubKey(registryPath).SetValue("GoldenTest", DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss"));

                            // Kiểm tra giá trị đã ghi
                            string value = Registry.GetValue(@"HKEY_CURRENT_USER\" + registryPath, "GoldenTest", null) as string;
                            if (value == null)
                            {
                                SetLabelText(lblStatus, "Không lưu được thời gian test Golden => Gọi TE-Pro");
                                return;
                            }
                        }
                    }

                    if (!Environment.MachineName.ToUpper().Equals("RTT-9600"))
                    {
                        Registry.CurrentUser.CreateSubKey(registryPath).SetValue("Unlock_Status", "1");

                        string Unlock_Status = Registry.GetValue(@"HKEY_CURRENT_USER\" + registryPath, "Unlock_Status", null) as string;
                        if (Unlock_Status == null)
                        {
                            SetLabelText(lblStatus, "Chương trình lỗi => Gọi TE-Pro");
                            return;
                        }
                    }


                    ChangeStatus(Status.PASS);
                    final_result = "PASS";
                    Main_info += "1,";
                    old_sn = "";
                    total_pass_qty++;
                    fail_count = 0;
                    fail_fixclose_count = 0;
                }
                else
                {
                    ChangeStatus(Status.FAIL);
                    final_result = "FAIL";
                    Main_info += "0,";
                    Error_info += error_code + "," + error_description + "," + fail_value + "|";
                    old_sn = testDUT.mlbsn;
                    total_fail_qty++;
                    if (SFCSmode == SFCS_mode.ON)
                    {
                        fail_count++;
                        if (customer_error_code == "FIX.CLOSE")
                        {
                            fail_fixclose_count++;
                        }
                    }

                    fail_list += testDUT.mlbsn + ", " + error_code + " ," + error_description + "\r\n";
                }
                UpdateYR();

                //#region Save .bin file for MBFT
                ////string jes1 = "2144010325,2144010332,2144010333,2144010334,2144010335,2144010336,2144010337,2144010338,2144010339,2144010340";
                ////string jes2 = "2144010326,2144010341,2144010342,2144010343";
                ////string jes3 = "2144010327,2144010349,2144010350,2144010351";
                ////string jes4 = "2144010328,2144010344,2144010352,2144010353,2144010354"; 
                ////string jes5 = "2144010324,2144010355,2144010356,2144010357,2144010358,2144010359";
                ////string jes6 = "2144010329,2144010360,2144010361,2144010362";
                ////string jes7 = "2144010330,2144010363,2144010364,2144010365";
                ////string jes8 = "2144010331,2144010366,2144010367,2144010368,2144010369";

                //string JDS0a = "2144010498";
                //string JDS0b = "2144010499";
                //string JDS1 = "2144010502";
                //string JDS2 = "2144010503";
                //string JDS3 = "2144010504";
                //string JDS4 = "2144010508";
                //string JDS5 = "2144010505";
                //string JDS6 = "2144010506";
                //string JDS7 = "2144010507";

                //string JDF2a = "2144010530";
                //string JDF3 = "2144010531";
                //string JDF3a = "2144010532";
                //string JDF4 = "2144010533";
                //string JDF5 = "2144010534";
                //string JDF5a = "2144010535";

                //string cal_2g = IQ_Wifi_Path + "\\bdf_2G.bin";
                //string cal_5g = IQ_Wifi_Path + "\\bdf_5G.bin";
                //string cal_6g = IQ_Wifi_Path + "\\bdf_6G.bin";

                //if (SFCSmode == SFCS_mode.ON && _station == "MBFT" && !GoldenTest)
                //{
                //    if (!string.IsNullOrEmpty(testDUT.mo.Trim()))
                //    {
                //        if (JDS0a.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS0a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS0a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS0a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS0b.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS0b-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS0b-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS0b-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS1.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS1-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS1-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS1-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS2.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS2-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS2-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS2-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS3.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS3-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS3-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS3-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS4.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS4-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS4-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS4-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS5.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS5-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS5-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS5-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS6.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS6-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS6-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS6-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDS7.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDS7-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDS7-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDS7-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDF2a.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDF2a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDF2a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDF2a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDF3.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDF3-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDF3-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDF3-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDF3a.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDF3a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDF3a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDF3a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDF4.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDF4-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDF4-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDF4-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDF5.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDF5-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDF5-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDF5-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else if (JDF5a.Contains(testDUT.mo.Trim()))
                //        {
                //            cal_2g_new = IQ_Wifi_Path + "\\" + "JDF5a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + "JDF5a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + "JDF5a-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //        else
                //        {
                //            AddLog("MO haven't in MO list..");
                //            cal_2g_new = IQ_Wifi_Path + "\\" + testDUT.mo + "-" + Environment.MachineName + "-" + testDUT.mlbsn + "_2G.bin";
                //            cal_5g_new = IQ_Wifi_Path + "\\" + testDUT.mo + "-" + Environment.MachineName + "-" + testDUT.mlbsn + "_5G.bin";
                //            cal_6g_new = IQ_Wifi_Path + "\\" + testDUT.mo + "-" + Environment.MachineName + "-" + testDUT.mlbsn + "_6G.bin";
                //        }
                //    }
                //    else
                //    {
                //        cal_2g_new = IQ_Wifi_Path + "\\" + testDUT.mlbsn + "_2G.bin";
                //        cal_5g_new = IQ_Wifi_Path + "\\" + testDUT.mlbsn + "_5G.bin";
                //        cal_6g_new = IQ_Wifi_Path + "\\" + testDUT.mlbsn + "_6G.bin";
                //    }
                //    if (File.Exists(cal_2g) && File.Exists(cal_5g) && File.Exists(cal_6g))
                //    {
                //        if (File.Exists(cal_2g_new) || File.Exists(cal_5g_new) || File.Exists(cal_6g_new))
                //        {
                //            File.Delete(cal_2g_new);
                //            File.Delete(cal_5g_new);
                //            File.Delete(cal_6g_new);
                //        }
                //        Thread.Sleep(500);
                //        if (!File.Exists(cal_2g_new) && !File.Exists(cal_5g_new) && !File.Exists(cal_6g_new))
                //        {
                //            File.Move(cal_2g, cal_2g_new);
                //            File.Move(cal_5g, cal_5g_new);
                //            File.Move(cal_6g, cal_6g_new);
                //            Thread ftp_file = new Thread(() => UploadFTPFile(test_result, cal_2g_new, cal_5g_new, cal_6g_new));
                //            ftp_file.IsBackground = true;
                //            ftp_file.Start();
                //        }
                //    }
                //}
                //if (SFCSmode == SFCS_mode.OFF && _station == "MBFT" && !GoldenTest)
                //{
                //    cal_2g_new = IQ_Wifi_Path + "\\" + Environment.MachineName + "_" + testDUT.mlbsn + "_2G.bin";
                //    cal_5g_new = IQ_Wifi_Path + "\\" + Environment.MachineName + "_" + testDUT.mlbsn + "_5G.bin";
                //    cal_6g_new = IQ_Wifi_Path + "\\" + Environment.MachineName + "_" + testDUT.mlbsn + "_6G.bin";
                //    if (File.Exists(cal_2g) && File.Exists(cal_5g) && File.Exists(cal_6g))
                //    {
                //        if (File.Exists(cal_2g_new) || File.Exists(cal_5g_new) || File.Exists(cal_6g_new))
                //        {
                //            File.Delete(cal_2g_new);
                //            File.Delete(cal_5g_new);
                //            File.Delete(cal_6g_new);
                //        }
                //        Thread.Sleep(500);
                //        if (!File.Exists(cal_2g_new) && !File.Exists(cal_5g_new) && !File.Exists(cal_6g_new))
                //        {
                //            File.Move(cal_2g, cal_2g_new);
                //            File.Move(cal_5g, cal_5g_new);
                //            File.Move(cal_6g, cal_6g_new);
                //            Thread ftp_file = new Thread(() => UploadFTPFile(test_result, cal_2g_new, cal_5g_new, cal_6g_new));
                //            ftp_file.IsBackground = true;
                //            ftp_file.Start();
                //        }
                //    }
                //}
                //#endregion

                #region Save pathloss for SRF
                if (_station == "SRF" && chbsavepathloss.Checked)
                {
                    string pathloss1 = IQ_Wifi_Path + "\\path_loss_SRF.csv";
                    string pathloss2 = IQ_Wifi_Path + "\\path_loss_SRF_2.csv";

                    string pathloss1_new = IQ_Wifi_Path + "\\Pathloss_Bk\\" + Environment.MachineName + "_" + testDUT.mlbsn + "_" + DateTime.Now.ToString("yyyyMMddHHmmss") + "_path_loss_SRF.csv";
                    string pathloss2_new = IQ_Wifi_Path + "\\Pathloss_Bk\\" + Environment.MachineName + "_" + testDUT.mlbsn + "_" + DateTime.Now.ToString("yyyyMMddHHmmss") + "_path_loss_SRF_2.csv";

                    if (!Directory.Exists(IQ_Wifi_Path + "\\Pathloss_Bk"))
                    {
                        Directory.CreateDirectory(IQ_Wifi_Path + "\\Pathloss_Bk");
                    }
                    if (File.Exists(pathloss1))
                    {
                        File.Move(pathloss1, pathloss1_new);
                    }
                    if (File.Exists(pathloss2))
                    {
                        File.Move(pathloss2, pathloss2_new);
                    }
                }

                #endregion
                //Thread.Sleep(1000);
                //if (_station == "MBFT" || _station == "SRF")
                //{
                //    AddLog("BLE log: " + BLE_Log);
                //    AddLog("Wifi log: " + WIFI_Log);
                //}


                string new_txtlog = "";
                string txtLog = LogFilePath + log_time.Substring(0, 10) + "\\" + LogFileName;

                string txt_server_log = "/Data/" + _Product + "/Text/" + _PN + "/" + _station + "/" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + final_result + "/" + Path.GetFileName(txtLog);
                
                if (waive_6g_flag == 1)
                {
                    if (waive_6g)
                    {
                        new_txtlog = LogFilePath + log_time.Substring(0, 10) + "\\" + final_result + "\\" + LogFileName.Replace(".txt", "") + "_" + "SFIS_" + SFCSmode + "_" + final_result + "_" + error_code + "_Waive6G.txt";
                    }
                }
                else if (retest_5gcal)
                {
                    new_txtlog = LogFilePath + log_time.Substring(0, 10) + "\\" + final_result + "\\" + LogFileName.Replace(".txt", "") + "_" + "SFIS_" + SFCSmode + "_" + final_result + "_" + error_code + "_5GRX_Cal_Retest.txt";
                }
                else if (retest_Xtalcal)
                {
                    new_txtlog = LogFilePath + log_time.Substring(0, 10) + "\\" + final_result + "\\" + LogFileName.Replace(".txt", "") + "_" + "SFIS_" + SFCSmode + "_" + final_result + "_" + error_code + "_XtalCal_Retest.txt";
                }
                else
                {
                    if (mo_1p == "1")
                    {
                        new_txtlog = LogFilePath + log_time.Substring(0, 10) + "\\" + final_result + "\\" + LogFileName.Replace(".txt", "") + "_" + "SFIS_" + SFCSmode + "_" + final_result + "_" + error_code + "_1P.txt";
                    }
                    else
                    {
                        new_txtlog = LogFilePath + log_time.Substring(0, 10) + "\\" + final_result + "\\" + LogFileName.Replace(".txt", "") + "_" + Environment.MachineName + "_" + "SFIS_" + SFCSmode + "_" + final_result + "_" + error_code + ".txt";
                    }
                }

                string jsonLog = current_directory + @"\python\log\" + LogAPIPath + ".json";
                //AddLog(jsonLog);

                string directory_wifi = "";
                string fileNameWithoutExtension_wifi = "";
                string newFileName_wifi = "";
                string newPath_wifi = WIFI_Log;

                string directory_ble = "";
                string fileNameWithoutExtension_ble = "";
                string newFileName_ble = "";
                string newPath_ble = BLE_Log;

                if (final_result == "FAIL")
                {
                    if (File.Exists(WIFI_Log))
                    {
                        directory_wifi = Path.GetDirectoryName(WIFI_Log);
                        fileNameWithoutExtension_wifi = Path.GetFileNameWithoutExtension(WIFI_Log);
                        newFileName_wifi = fileNameWithoutExtension_wifi + "_" + error_code;
                        newPath_wifi = Path.Combine(directory_wifi, newFileName_wifi + ".txt");
                        File.Move(WIFI_Log, newPath_wifi);
                    }

                    if (File.Exists(BLE_Log))
                    {
                        directory_ble = Path.GetDirectoryName(BLE_Log);
                        fileNameWithoutExtension_ble = Path.GetFileNameWithoutExtension(BLE_Log);
                        newFileName_ble = fileNameWithoutExtension_ble + "_" + error_code;
                        newPath_ble = Path.Combine(directory_ble, newFileName_ble + ".txt");
                        File.Move(BLE_Log, newPath_ble);
                    }
                }

                //Save log path to csv
                csv_txtlog = "/Data/" + _Product + "/Text/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + final_result + "/" + Path.GetFileName(new_txtlog);
                csv_jsonlog = "/Data/" + _Product + "/Json/" + testmode + "/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + final_result + "/" + Path.GetFileName(jsonLog);
                csv_ble = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + final_result + "/" + Path.GetFileName(newPath_ble);
                csv_wifi = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + final_result + "/" + Path.GetFileName(newPath_wifi);
                csv_cali = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + final_result + "/" + Path.GetFileName(Cali_Log);
                Thread.Sleep(100);

                Main_info += csv_txtlog + "," + version + "," + Environment.MachineName + "," + CycleTime + "," + DateTime.Now.ToString("MM/dd/yyyy HH:mm:ss") + "," + csv_wifi + "," + csv_ble + ",,,,";

                SaveToCSV();

                if (SFCSmode == SFCS_mode.ON)
                {
                    SaveTo_CustomerFTP();
                }
                
                BackupLocalLog(txtLog, new_txtlog);

                #region Send log infor to Truyen tool
                try
                {
                    if (string.IsNullOrEmpty(testDUT.mlbsn))
                    {
                        testDUT.mlbsn = "GGB4500000000000";
                    }
                    finish_time = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                    Data_API dt_API = new Data_API();
                    dt_API.product = _Product;
                    dt_API.mo = testDUT.mo;
                    if (SFCSmode == SFCS_mode.ON)
                    {
                        dt_API.onSfis = "on";
                    }
                    else
                    {
                        dt_API.onSfis = "off";
                    }
                    dt_API.line = "LADRO";
                    dt_API.pnname = _PN;
                    dt_API.mode = Stage_mode;
                    dt_API.station = _station;
                    dt_API.pcname = PC_NAME;
                    dt_API.position = "";
                    dt_API.mlbsn = testDUT.mlbsn;
                    dt_API.sn = testDUT.mlbsn;
                    dt_API.ethernetmac = testDUT.ethernetmac;
                    dt_API.test_software_version = version;
                    dt_API.error_code = error_code;
                    dt_API.error_details = error_description;
                    dt_API.start_time = start_time;
                    dt_API.finish_time = finish_time;
                    if (test_result && sfis_result)
                    {
                        dt_API.status = "passed";
                    }
                    else
                    {
                        dt_API.status = "failed";
                    }

                    dt_API.tests = test_items_json.Values.ToList<API_TestItem>();

                    string json = JsonConvert.SerializeObject(dt_API, Formatting.Indented);
                    string data_api_filename = testDUT.mlbsn + "_" + PC_NAME + "_" + testmode.ToString() + "_" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture);

                    if (!Directory.Exists(current_directory + @"\data\"))
                    {
                        Directory.CreateDirectory(current_directory + @"\data\");
                    }

                    File.WriteAllText(current_directory + @"\data\" + data_api_filename + ".json", json);
                    Thread.Sleep(300);

                    string error = "";
                    string received = "";
                    string command = "";
                    if (_station == "MBFT" || _station == "SRF")
                    {
                        command = "java -jar UploadLogAPI.jar " + ftpServerIP + " " + @"data\" + data_api_filename + ".json" + " " + new_txtlog + " " + @"python\log\litepoint.zip" + " " + Cali_Log;
                    }
                    else
                    {
                        command = "java -jar UploadLogAPI.jar " + ftpServerIP + " " + @"data\" + Path.GetFileName(data_api_filename) + ".json" + " " + new_txtlog;
                    }
                    //AddLog("Send data API : " + command);
                    dos.ExecuteCMDWithInputStream(current_directory, command, ref error, ref received);

                    if (!String.IsNullOrEmpty(error))
                    {
                        AddLog("Error : " + error);
                    }
                    AddLog(received);
                    //string[] lines = received.Trim().Split(new string[] { Environment.NewLine }, StringSplitOptions.None);

                    //for (int i = lines.Length - 1; i >= 0; i--)
                    //{
                    //    if (lines[i].Trim().StartsWith("200"))
                    //    {
                    //        return true;
                    //    }
                    //}
                }
                catch (Exception ex)
                {
                    AddLog(ex.Message);
                    AddLog(ex.StackTrace);
                }
                #endregion

                AddLog("Start upload data to Mydas..");
                Thread mydas = new Thread(SendToMyDas);
                mydas.IsBackground = true;
                mydas.Start();

                Thread.Sleep(300);

                Thread ftp_log = new Thread(() => UploadFTPLog(testmode.ToString(), test_result, new_txtlog, jsonLog, newPath_ble, newPath_wifi, Cali_Log, Xtal_Cali_Log, RX_Cali_Log));
                ftp_log.IsBackground = true;
                ftp_log.Start();

                rtbForcus(rtbSFCS);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message + "\r\n" + ex.StackTrace);
                Environment.Exit(0);
            }
        }

        private void DeleteOldLog(string path)
        {
            try
            {
                if (Directory.Exists(path))
                {
                    string[] files = Directory.GetFiles(path);
                    foreach (string f in files)
                    {
                        File.Delete(f);
                    }
                }
            }
            catch (Exception ex)
            {
                AddLog("Delete old log exception : " + ex.Message);
            }
        }

        private delegate void drtbForcus(RichTextBox rtb);
        private void rtbForcus(RichTextBox rtb)
        {
            if (this.InvokeRequired)
            {
                drtbForcus d = new drtbForcus(rtbForcus);
                this.Invoke(d, new object[] { rtb });
            }
            else
            {
                //rtb.Text = "";
                rtb.Focus();
            }
        }

        private bool UploadEeroAPI()
        {
            try
            {
                string api_file_name = LogAPIPath;
                //GenerateEeroAPI(ref api_file_name);

                string error = "";
                string received = "";
                string command = py_send_api + " " + @"log\" + Path.GetFileNameWithoutExtension(api_file_name);
                AddLog("Send API : " + command);
                dos.ExecuteCMDWithInputStream(current_directory + @"\python", command, ref error, ref received);

                if (!String.IsNullOrEmpty(error))
                {
                    AddLog("Error : " + error);
                    return false;
                }

                AddLog(received);
                string[] lines = received.Trim().Split(new string[] { Environment.NewLine }, StringSplitOptions.None);

                for (int i = lines.Length - 1; i >= 0; i--)
                {
                    if (lines[i].Trim().StartsWith("200"))
                    {
                        return true;
                    }
                }

                return false;

            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
            return false;
        }
        DBOp db = new DBOp();
        private void SendToMyDas()
        {
            if (!GoldenTest)
            {
                if (testmode == TestMode.Debug)
                {
                    AddLog("Debug test => No send Mydas.");
                }
                else
                {
                    AddLog("===================== MYDAS =====================");
                    AddLog("Mydas IP : " + mydas_ip);
                    AddLog("DetailInfo : [" + Detail_info + "]");
                    AddLog("ErrorInfo : [" + Error_info + "]");
                    AddLog("MainInfo : [" + Main_info + "]");
                    AddLog("Send Mydas data : " + _Product + "," + _station + "," + _PN + ",3.0," + Detail_info + "," + Error_info + "," + Main_info);

                    try
                    {
                        PTSC.ConnectNetPTS conn = new ConnectNetPTS(Environment.MachineName, "2.0", "3.0", _Product, _station, _PN);

                        bool send = conn.SendToMyDas(mydas_ip, Detail_info, Error_info, Main_info);
                        if (send)
                        {
                            AddLog("Insert Mydas OK.");
                        }
                        else
                        {
                            AddLog("Insert Mydas Fail.");
                        }
                    }
                    catch (Exception ex)
                    {
                        AddLog("Send Mydas have exception : " + ex.Message);
                    }
                }
            }
            else
            {
                AddLog("Golden test => No send Mydas");
            }
        }

        private void UploadFTPLog(string testmode, bool test_rs, string txtLog, string jsonLog, string BLELog = "", string WIFILog = "", string CaliLog = "", string Xtal_CaliLog = "", string RX_CaliLog = "")
        {
            try
            {
                string error = "";
                string test_result = test_rs ? "PASS" : "FAIL";
                ftpLog.ConnectServer();
                #region txt log
                try
                {
                    string txt_server = "/Data/" + _Product + "/Text/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(txtLog);

                    ftpLog.UploadToFTP(txtLog, txt_server, false, ref error);
                    AddLog("Upload txt log done..");
                }
                catch (Exception txtEx)
                {
                    AddLog("Upload txt log exception : " + txtEx.Message);
                }

                #endregion

                #region json
                try
                {
                    string json_server = "/Data/" + _Product + "/Json/" + testmode + "/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(jsonLog);
                    if (File.Exists(jsonLog))
                    {
                        ftpLog.UploadToFTP(jsonLog, json_server, false, ref error);
                        AddLog("Upload json log done..");
                    }
                }
                catch (Exception jsonEx)
                {
                    AddLog("Upload json log exception : " + jsonEx.Message);
                }

                #endregion

                #region IQ
                if (_station == "MBFT" || _station == "SRF")
                {
                    #region upload BLE log
                    try
                    {
                        string IQ_server = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(BLELog);
                        if (File.Exists(BLELog))
                        {
                            ftpLog.UploadToFTP(BLELog, IQ_server, false, ref error);
                            AddLog("Upload BLE log done..");
                        }
                    }
                    catch (Exception IQEx)
                    {
                        AddLog("Upload BLE log exception : " + IQEx.Message);
                    }
                    #endregion

                    #region upload Wifi Log
                    try
                    {
                        string IQ_server = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(WIFILog);
                        if (File.Exists(WIFILog))
                        {
                            ftpLog.UploadToFTP(WIFILog, IQ_server, false, ref error);
                            AddLog("Upload WIFI log done..");
                        }
                    }
                    catch (Exception IQEx)
                    {
                        AddLog("Upload WIFI log exception : " + IQEx.Message);
                    }
                    #endregion

                    #region upload Cali Log
                    try
                    {
                        string IQ_server = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(CaliLog);
                        if (File.Exists(CaliLog))
                        {
                            ftpLog.UploadToFTP(CaliLog, IQ_server, false, ref error);
                            AddLog("Upload TX Cali file done..");
                        }
                    }
                    catch (Exception IQEx)
                    {
                        AddLog("Upload Cali log exception : " + IQEx.Message);
                    }
                    #endregion
                    #region upload Xtal Cali Log
                    try
                    {
                        string IQ_server = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(Xtal_CaliLog);
                        if (File.Exists(Xtal_CaliLog))
                        {
                            ftpLog.UploadToFTP(Xtal_CaliLog, IQ_server, false, ref error);
                            AddLog("Upload Xtal Cali file done..");
                        }
                    }
                    catch (Exception IQEx)
                    {
                        AddLog("Upload Cali log exception : " + IQEx.Message);
                    }
                    #endregion
                    #region upload RX Cali Log
                    try
                    {
                        string IQ_server = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(RX_CaliLog);
                        if (File.Exists(RX_CaliLog))
                        {
                            ftpLog.UploadToFTP(RX_CaliLog, IQ_server, false, ref error);
                            AddLog("Upload RX Cali file done..");
                        }
                    }
                    catch (Exception IQEx)
                    {
                        AddLog("Upload RX Cali log exception : " + IQEx.Message);
                    }
                    #endregion
                }
                #endregion
            }
            catch (Exception ex)
            {
                AddLog("Upload FTP Exception : " + ex.Message);
            }
            finally
            {
                ftpLog.Close();
            }
        }

        public void UploadFTPLog_Cali(string CaliLog = "")
        {
            try
            {
                string error = "";
                ftpLog.ConnectServer();

                #region IQ
                if (_station == "MBFT" || _station == "SRF")
                {
                    #region upload Cali Log
                    try
                    {
                        string IQ_server = "/Data/" + _Product + "/IQ/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/FAIL/" + Path.GetFileName(CaliLog);
                        if (File.Exists(CaliLog))
                        {
                            ftpLog.UploadToFTP(CaliLog, IQ_server, false, ref error);
                            AddLog("Upload Cali log done..");
                        }
                    }
                    catch (Exception IQEx)
                    {
                        AddLog("Upload Cali log exception : " + IQEx.Message);
                    }
                    #endregion
                }
                #endregion
            }
            catch (Exception ex)
            {
                AddLog("Upload FTP Exception : " + ex.Message);
            }
            finally
            {
                ftpLog.Close();
            }
        }

        private void UploadFTPFile(bool test_rs, string file1, string file2, string file3)
        {
            try
            {
                string error = "";
                string test_result = test_rs ? "PASS" : "FAIL";
                ftpLog.ConnectServer();
                try
                {
                    string txt_server1 = "/Data/" + _Product + "/Cali/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(file1);

                    ftpLog.UploadToFTP(file1, txt_server1, false, ref error);
                    Thread.Sleep(200);
                    AddLog("Save 2G Cali file passed.");
                    string txt_server2 = "/Data/" + _Product + "/Cali/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(file2);

                    ftpLog.UploadToFTP(file2, txt_server2, false, ref error);
                    Thread.Sleep(200);
                    AddLog("Save 5G Cali file passed.");
                    string txt_server3 = "/Data/" + _Product + "/Cali/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + PC_NAME + "/" + test_result + "/" + Path.GetFileName(file3);

                    ftpLog.UploadToFTP(file3, txt_server3, false, ref error);
                    AddLog("Save 6G Cali file passed.");
                }
                catch (Exception txtEx)
                {
                    AddLog("Upload Cali file exception : " + txtEx.Message);
                }
            }
            catch (Exception ex)
            {
                AddLog("Upload FTP Exception : " + ex.Message);
            }
            finally
            {
                ftpLog.Close();
            }
        }

        public void AddToEeroAPI(string api_name, bool status, string value, int id, bool time = false)
        {
            if (limits.limits.ContainsKey(api_name) && customer_error_code == "")
            {
                DateTime endTime = DateTime.Now;
                ItemLimits il = limits.limits[api_name];

                if (il.limit_type == "LIMIT")
                {
                    if (value == "FAIL")
                    {
                        value = "-1";
                    }
                }

                API_TestItem i = new API_TestItem();
                i.upper_limit = il.upper_limit;
                i.lower_limit = il.lower_limit;
                i.status = status == true ? "passed" : "failed";
                i.finish_time = endTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                i.test_name = api_name;

                #region Add ErrorCode
                if (!status)
                {
                    if (error_code == "")
                    {
                        string error_des = i.test_name;
                        if (il.limit_type == "LIMIT")
                        {
                            double dvalue, ll, ul;
                            Double.TryParse(value, out dvalue);
                            Double.TryParse(il.lower_limit, out ll);
                            Double.TryParse(il.upper_limit, out ul);

                            if (dvalue == -1)
                            {
                                error_des = i.test_name;
                            }
                            else if (dvalue < ll)
                            {
                                error_des = error_des + "_tooLow";
                            }
                            else if (dvalue > ul)
                            {
                                error_des = error_des + "_tooHigh";
                            }
                        }

                        if (!ErrorCodeList.ContainsKey(error_des))
                        {
                            if (_PN == "Golden" || _PN.Contains("Customer") || _PN.Contains("Loop") || _PN.Contains("SWEEP") || _PN.Contains("Validation"))
                            {
                                error_code = "UNKNOW";
                                error_description = error_des;
                            }
                            else
                            {
                                AddLog("Don't have error code of \"" + error_des + "\"");
                                MessageBox.Show("Don't have error code of \"" + error_des + "\"");
                                Environment.Exit(0);
                            }
                        }
                        else
                        {
                            error_code = ErrorCodeList[error_des];
                            error_description = error_des;
                        }

                        customer_error_code = error_code;
                        customer_error_des = error_description;
                    }
                    else if (customer_error_code == "")
                    {
                        customer_error_code = error_code;
                        customer_error_des = error_description;
                    }

                    if (parselog_error)
                    {
                        customer_error_code = "PARSE.LOG";
                        customer_error_des = "parse_log_exception";
                    }
                }
                #endregion

                i.error_code = status == true ? "" : customer_error_code;

                if (time)
                {
                    i.start_time = ListItems[id].StartTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                }
                else
                {
                    i.start_time = endTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                }

                i.test_value = value;
                i.units = il.units;
                if (test_items_json.ContainsKey(api_name))
                {
                    test_items_json[api_name] = i;
                }
                else
                {
                    test_items_json.Add(api_name, i);
                }

                AddToCSV(api_name, value);
            }
            else
            {
                if (api_name.Contains("temp") && customer_error_code == "")
                {
                    DateTime endTime = DateTime.Now;
                    string api_limit = api_name.Replace("_0", "").Replace("_1", "").Replace("_2", "").Replace("_3", "").Trim();
                    ItemLimits il = limits.limits[api_limit];

                    if (il.limit_type == "LIMIT")
                    {
                        if (value == "FAIL")
                        {
                            value = "-1";
                        }
                    }

                    API_TestItem i = new API_TestItem();
                    i.upper_limit = il.upper_limit;
                    i.lower_limit = il.lower_limit;
                    i.status = status == true ? "passed" : "failed";
                    i.finish_time = endTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                    i.test_name = api_name;

                    #region Add ErrorCode
                    if (!status)
                    {
                        if (error_code == "")
                        {
                            string error_des = i.test_name;
                            if (il.limit_type == "LIMIT")
                            {
                                double dvalue, ll, ul;
                                Double.TryParse(value, out dvalue);
                                Double.TryParse(il.lower_limit, out ll);
                                Double.TryParse(il.upper_limit, out ul);

                                if (dvalue == -1)
                                {
                                    error_des = i.test_name;
                                }
                                else if (dvalue < ll)
                                {
                                    error_des = error_des + "_tooLow";
                                }
                                else if (dvalue > ul)
                                {
                                    error_des = error_des + "_tooHigh";
                                }
                            }

                            if (!ErrorCodeList.ContainsKey(error_des))
                            {
                                if (_PN == "Golden" || _PN.Contains("Customer") || _PN.Contains("Loop") || _PN.Contains("SWEEP") || _PN.Contains("Validation"))
                                {
                                    error_code = "UNKNOW";
                                    error_description = error_des;
                                }
                                else
                                {
                                    AddLog("Don't have error code of \"" + error_des + "\"");
                                    MessageBox.Show("Don't have error code of \"" + error_des + "\"");
                                    Environment.Exit(0);
                                }
                            }
                            else
                            {
                                error_code = ErrorCodeList[error_des];
                                error_description = error_des;
                            }

                            customer_error_code = error_code;
                            customer_error_des = error_description;
                        }
                        else if (customer_error_code == "")
                        {
                            customer_error_code = error_code;
                            customer_error_des = error_description;
                        }
                    }
                    #endregion

                    i.error_code = status == true ? "" : customer_error_code;

                    if (time)
                    {
                        i.start_time = ListItems[id].StartTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                    }
                    else
                    {
                        i.start_time = endTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                    }

                    i.test_value = value;
                    i.units = il.units;
                    if (test_items_json.ContainsKey(api_name))
                    {
                        test_items_json[api_name] = i;
                    }
                    else
                    {
                        test_items_json.Add(api_name, i);
                    }

                    AddToCSV(api_name, value);
                }
            }

        }

        private void ResetCSV()
        {
            try
            {
                foreach (string k in CSV.Keys.ToList())
                {
                    CSV[k] = "";
                }
            }
            catch (Exception ex)
            {
                AddLog("Reset CSV exception : " + ex.Message);
            }
        }

        private void AddToCSV(string key, string value)
        {
            try
            {
                if (CSV.ContainsKey(key))
                {
                    CSV[key] = value;
                }
            }
            catch (Exception ex)
            {
                AddLog("AddToCSV Exception : " + ex.Message);
            }
        }

        private void SaveToCSV()
        {
            try
            {
                string serverFile = "/Data/" + _Product + "/Text/" + _PN + "/" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + _station + "_" + PC_NAME + "_Ver" + csv_ver + "_" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".csv";
                string test_result = CheckGoNoGo() ? "PASS" : "FAIL";
                string localFile = current_directory + "\\test_result.csv";
                string error = "";
                string title = "SN,MO,SFCS MODE,PC_NAME,Start Time, Finish Time,Cycle Time, Test Result, Error Code, Error Description, Txt_Path, Json_Path, BLE_Path, Wifi_Path, Cali_Path";
                string content = testDUT.mlbsn + "," + testDUT.mo + "," + SFCSmode + "," + PC_NAME + "," + start_time + "," + finish_time + "," + testTime + "," + test_result + "," + error_code + "," + error_description + "," + csv_txtlog + "," + csv_jsonlog + "," + csv_ble + "," + csv_wifi + "," + csv_cali;
                ftpLog.ConnectServer();

                foreach (string k in CSV.Keys)
                {
                    title += "," + k;
                    content += "," + CSV[k];
                }
                if (!ftpLog.FileExits(serverFile, ref error))
                {
                    if (error != "")
                    {
                        AddLog("Check File Exits Exception : " + error);
                        return;
                    }

                    WriteToFile(localFile, title + "\r\n" + content, false);
                }
                else
                {
                    WriteToFile(localFile, content, false);
                }

                ftpLog.UploadToFTP(localFile, serverFile, true, ref error);
                if (error != "")
                {
                    AddLog("Upload CSV FAIL : " + error);
                }

            }
            catch (Exception ex)
            {
                AddLog("SaveToCSV Exception : " + ex.Message);
            }
            finally
            {
                ftpLog.Close();
            }
        }
        private void SaveTo_CustomerFTP()
        {
            try
            {
                string serverFile = "/Allegro_P1/" + _PN + "_" + _station + "/"
                        + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + "/" + _station + "_" + PC_NAME + "_Ver" + csv_ver + "_" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".csv";
                string test_result = CheckGoNoGo() ? "PASS" : "FAIL";
                string localFile = current_directory + "\\customer.csv";
                string error = "";
                string title = "DEVICE_TYPE,STATION_TYPE,FACILITY_ID,LINE_ID,FIXTURE_ID,DUT_POSITION,SN,MO,FW_VERSION,SW_VERSION,START_TIME,TEST_DURATION,DUT_TEST_RESULT,FIRST_FAIL";
                string content = _Product + "," + _station + ",AmbitVN," + line + "," + PC_NAME + ",1," + testDUT.mlbsn + "," + Current_MO + "," + testDUT.ver + "," + version + "," + start_time + "," + testTime + "," + test_result + "," + error_code;
                customer_ftp.ConnectServer();

                foreach (string k in CSV.Keys)
                {
                    title += "," + k.ToUpper();
                    content += "," + CSV[k];
                }
                if (!customer_ftp.FileExits(serverFile, ref error))
                {
                    if (error != "")
                    {
                        AddLog("Check File Exits Exception : " + error);
                        return;
                    }

                    WriteToFile(localFile, title + "\r\n" + content, false);
                }
                else
                {
                    WriteToFile(localFile, content, false);
                }

                customer_ftp.UploadToFTP(localFile, serverFile, true, ref error);
                if (error != "")
                {
                    AddLog("Upload customer CSV FAIL : " + error);
                }

            }
            catch (Exception ex)
            {
                AddLog("SaveTo_CustomerFTP Exception : " + ex.Message + "\r\n" + ex.StackTrace);
            }
            finally
            {
                customer_ftp.Close();
            }
        }
        private void GenerateEeroAPI(ref string api_file_name)
        {
            try
            {
                if (string.IsNullOrEmpty(testDUT.mlbsn))
                {
                    testDUT.mlbsn = "GGB4500000000000";
                }
                finish_time = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                EERO_API eERO_API = new EERO_API();
                eERO_API.mode = testmode.ToString().ToLower();
                eERO_API.station_name = PC_NAME;
                eERO_API.error_code = customer_error_code;
                eERO_API.error_details = customer_error_des;
                eERO_API.position = "";
                eERO_API.serial = testDUT.mlbsn;
                eERO_API.station_type = _station;
                eERO_API.test_software_version = version;
                eERO_API.finish_time = finish_time;
                eERO_API.start_time = start_time;
                eERO_API.status = CheckGoNoGo() == true ? "passed" : "failed";
                eERO_API.tests = test_items_json.Values.ToList<API_TestItem>();

                string json = JsonConvert.SerializeObject(eERO_API, Formatting.Indented);
                api_file_name = testDUT.mlbsn + "_" + PC_NAME + "_" + testmode.ToString() + "_" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture);

                if (!Directory.Exists(current_directory + @"\python\log\"))
                {
                    Directory.CreateDirectory(current_directory + @"\python\log\");
                }

                File.WriteAllText(current_directory + @"\python\log\" + api_file_name + ".json", json);

            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
        }

        private void GenerateLogTxt()
        {
            try
            {
                if (string.IsNullOrEmpty(testDUT.mlbsn))
                {
                    testDUT.mlbsn = "GGB4500000000000";
                }
                string file_name = testDUT.mlbsn + "_" + PC_NAME + "_" + testmode.ToString() + "_" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
                string filePath = current_directory + @"\python\log\" + file_name + "_serial.txt";
                File.WriteAllText(current_directory + @"\python\log\" + file_name + "_serial.txt", _formDetail.GetAllLog());
                if (File.Exists(filePath.Replace(".txt", ".zip")))
                {
                    File.Delete(filePath.Replace(".txt", ".zip"));
                }
                using (ZipArchive zip = ZipFile.Open(filePath.Replace(".txt", ".zip"), ZipArchiveMode.Create))
                {
                    zip.CreateEntryFromFile(filePath, file_name + "_serial.txt");
                }
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
        }

        public void GenerateIQLog(string file_name, string content, string type)
        {
            string log_all = "";
            try
            {
                AddLog("Generate IQ " + type + " log ...");
                if (type == "BLE")
                {
                    BLE_Log = current_directory + @"\python\log\" + file_name + ".txt";
                }
                else if (type == "WIFI")
                {
                    WIFI_Log = current_directory + @"\python\log\" + file_name + ".txt";
                }
                if (!Directory.Exists(current_directory + @"\python\log"))
                {
                    Directory.CreateDirectory(current_directory + @"\python\log");
                }
                File.WriteAllText(current_directory + @"\python\log\" + file_name + ".txt", content);
                Thread.Sleep(500);
                if (!File.Exists(current_directory + @"\python\log\" + file_name + ".txt"))
                {
                    AddLog("Write log by log_all");
                    if (type == "WIFI")
                    {
                        log_all = IQ_Wifi_Path + "\\Log\\Log_all.txt";
                    }
                    else if (type == "BLE")
                    {
                        log_all = IQ_BLE_Path + "\\Log\\Log_all.txt";
                    }
                    File.Copy(log_all, current_directory + @"\python\log\" + file_name + ".txt", true);
                    AddLog("Write done..");
                }
                //if (type == "BLE")
                //{
                //    BLE_Log = current_directory + @"\python\log\" + file_name + ".txt";
                //}
                //else if (type == "WIFI")
                //{
                //    WIFI_Log = current_directory + @"\python\log\" + file_name + ".txt";
                //}
                //File.WriteAllText(current_directory + @"\python\log\" + file_name + ".txt", content);
                //try
                //{
                //    File.WriteAllText(current_directory + @"\python\log\" + file_name + ".txt", content);
                //    Thread.Sleep(500);
                //    if (!File.Exists(current_directory + @"\python\log\" + file_name + ".txt"))
                //    {
                //        AddLog("Write log have exception => Copy Log_all..");
                //        if (type == "WIFI")
                //        {
                //            log_all = IQ_Wifi_Path + "\\Log\\Log_all.txt";
                //        }
                //        else if (type == "BLE")
                //        {
                //            log_all = IQ_BLE_Path + "\\Log\\Log_all.txt";
                //        }
                //        File.Copy(log_all, current_directory + @"\python\log\" + file_name + ".txt", true);
                //        AddLog("Copy done..");
                //    }
                //    if (type == "BLE")
                //    {
                //        BLE_Log = current_directory + @"\python\log\" + file_name + ".txt";
                //    }
                //    else if (type == "WIFI")
                //    {
                //        WIFI_Log = current_directory + @"\python\log\" + file_name + ".txt";
                //    }
                //}
                //catch
                //{
                //    AddLog("Write log have exception => Copy Log_all..");
                //    if (type == "WIFI")
                //    {
                //        log_all = IQ_Wifi_Path + "\\Log\\Log_all.txt";
                //    }
                //    else if (type == "BLE")
                //    {
                //        log_all = IQ_BLE_Path + "\\Log\\Log_all.txt";
                //    }
                //    File.Copy(log_all, current_directory + @"\python\log\" + file_name + ".txt", true);
                //    AddLog("Copy done..");
                //    if (type == "BLE")
                //    {
                //        BLE_Log = current_directory + @"\python\log\" + file_name + ".txt";
                //    }
                //    else if (type == "WIFI")
                //    {
                //        WIFI_Log = current_directory + @"\python\log\" + file_name + ".txt";
                //    }
                //}
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
        }

        private void ZipIQLog()
        {
            try
            {
                if (File.Exists(current_directory + @"\python\log\litepoint.zip"))
                {
                    File.Delete(current_directory + @"\python\log\litepoint.zip");
                }

                using (ZipArchive zip = ZipFile.Open(current_directory + @"\python\log\litepoint.zip", ZipArchiveMode.Create))
                {
                    if (File.Exists(BLE_Log))
                    {
                        zip.CreateEntryFromFile(BLE_Log, Path.GetFileName(BLE_Log));
                    }
                    if (File.Exists(WIFI_Log))
                    {
                        zip.CreateEntryFromFile(WIFI_Log, Path.GetFileName(WIFI_Log));
                    }

                }
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
        }

        private void SetRtbText(RichTextBox rtb, string text)
        {
            if (rtb.InvokeRequired)
            {
                dSetRtbText d = new dSetRtbText(SetRtbText);
                rtb.Invoke(d, new object[] { rtb, text });
            }
            else
            {
                rtb.Text = text;
            }
        }

        private bool TestFunction(int i, int retry_time)
        {
            try
            {
                bool test_result = false;
                switch (ListItems[i].ItemDes)
                {
                    case "GenerateNodeFromBarcode":
                        test_result = tf.GenerateNodeFromBarcode(i);
                        break;
                    case "GetMacFromShopFloor":
                        test_result = tf.GetMacFromShopFloor(i);
                        break;
                    case "GetMOFromShopFloor":
                        test_result = tf.GetMOFromShopFloor(i);
                        break;
                    case "GetPNName":
                        test_result = tf.GetPNName(i);
                        break;
                    case "Fixture_Control":
                        test_result = tf.Fixture_Control(i);
                        break;
                    case "USB_ABSideTest":
                        test_result = tf.USB_ABSideTest(i, retry_time);
                        break;
                    case "PowerControl_Allegro":
                        test_result = tf.PowerControl_Allegro(i, retry_time);
                        break;
                    case "OpenShort":
                        test_result = tf.OpenShort(i, retry_time);
                        break;
                    case "VoltageTest":
                        test_result = tf.VoltageTest(i);
                        break;
                    case "ThermalShutdown":
                        test_result = tf.ThermalShutdown(i, retry_time);
                        break;
                    case "ThermalShutdown_v":
                        test_result = tf.ThermalShutdown_v(i);
                        break;
                    case "PING_IP":
                        test_result = tf.PING_IP(i);
                        break;
                    case "eth_ping":
                        test_result = tf.eth_ping(i);
                        break;
                    case "UbootIDLE_I":
                        test_result = tf.UbootIDLE_I(i);
                        break;
                    case "UbootIDLE_V":
                        test_result = tf.UbootIDLE_V(i);
                        break;
                    case "TelnetDUT":
                        test_result = tf.TelnetDUT(i);
                        break;
                    case "SendCommandToDUT_Telnet":
                        test_result = tf.SendCommandToDUT_Telnet(i);
                        break;
                    case "SendCommandToDUT_COM":
                        test_result = tf.SendCommandToDUT_COM(i);
                        break;
                    case "SpeedEthValid":
                        test_result = tf.SpeedEthValid(i);
                        break;
                    case "SpeedEthValid_Loop":
                        test_result = tf.SpeedEthValid_Loop(i);
                        break;
                    case "Loop_Temperature":
                        test_result = tf.Loop_Temperature(i);
                        break;
                    case "Connect_SendCmd":
                        test_result = tf.Connect_SendCmd(i);
                        break;
                    case "Nand_Badblocks":
                        test_result = tf.Nand_Badblocks(i, retry_time);
                        break;
                    case "CheckTestImageVersion":
                        test_result = tf.CheckTestImageVersion(i, retry_time);
                        break;
                    case "CheckBRV":
                        test_result = tf.CheckBRV(i, retry_time);
                        break;
                    case "DD_SPEED":
                        test_result = tf.DD_SPEED(i, retry_time);
                        break;
                    case "Check_DUT_USB":
                        test_result = tf.Check_DUT_USB(i);
                        break;
                    case "CheckUBootVersion":
                        test_result = tf.CheckUBootVersion(i);
                        break;
                    case "CheckModelName":
                        test_result = tf.CheckModelName(i);
                        break;
                    case "CheckQSDKver":
                        test_result = tf.CheckQSDKver(i);
                        break;
                    case "HWVerCheck":
                        test_result = tf.HWVerCheck(i);
                        break;
                    case "HWVerCheck_JPS4":
                        test_result = tf.HWVerCheck_JPS4(i);
                        break;
                    case "CheckLEDModel":
                        test_result = tf.CheckLEDModel(i);
                        break;
                    case "CheckPHYModel":
                        test_result = tf.CheckPHYModel(i);
                        break;
                    case "CheckPHYStatus":
                        test_result = tf.CheckPHYStatus(i);
                        break;
                    case "Check_Secureboot":
                        test_result = tf.Check_Secureboot(i);
                        break;
                    case "CheckMMCModel":
                        test_result = tf.CheckMMCModel(i);
                        break;
                    case "TPG_CheckSum":
                        test_result = tf.TPG_CheckSum(i);
                        break;
                    case "BZT_BootLoader":
                        test_result = tf.BZT_BootLoader(i);
                        break;
                    case "CheckQSDKVersion":
                        test_result = tf.CheckQSDKVersion(i);
                        break;
                    case "WriteInfor":
                        test_result = tf.WriteInfor(i, retry_time);
                        break;
                    case "MMCReadWriteSpeedTest":
                        test_result = tf.MMCReadWriteSpeedTest(i, retry_time);
                        break;
                    case "USB_Detect":
                        test_result = tf.USB_Detect(i, retry_time);
                        break;
                    case "USBReadWriteTest":
                        test_result = tf.USBReadWriteTest(i, retry_time);
                        break;
                    case "ResetButtonTest":
                        test_result = tf.ResetButtonTest(i, retry_time);
                        break;
                    case "ResetButtonTest_manual":
                        test_result = tf.ResetButtonTest_manual(i, retry_time);
                        break;
                    case "EthernetSpeedTest_tx":
                        test_result = tf.EthernetSpeedTest_tx(i, retry_time);
                        break;
                    case "EthernetSpeedTest_rx":
                        test_result = tf.EthernetSpeedTest_rx(i, retry_time);
                        break;
                    case "ThroughPut_Test":
                        test_result = tf.ThroughPut_Test(i, retry_time);
                        break;
                    case "ThroughPut_Test_RTT":
                        test_result = tf.ThroughPut_Test_RTT(i, retry_time);
                        break;
                    case "ThroughPut_Test_RTT_Multi":
                        test_result = tf.ThroughPut_Test_RTT_Multi(i, retry_time);
                        break;
                    case "WifiStart":
                        test_result = tf.WifiStart(i, retry_time);
                        break;
                    case "CheckDUTInfo":
                        test_result = tf.CheckDUTInfo(i, retry_time);
                        break;
                    case "Set_DUT_IP":
                        test_result = tf.Set_DUT_IP(i, retry_time);
                        break;
                    case "Reset_DUT_IP":
                        test_result = tf.Reset_DUT_IP(i, retry_time);
                        break;
                    case "Set_DUT_IP_ForRunin":
                        test_result = tf.Set_DUT_IP_ForRunin(i, retry_time);
                        break;
                    case "TrueItem":
                        test_result = tf.TrueItem(i);
                        break;
                    case "ScanWIFI":
                        test_result = tf.ScanWIFI(i, retry_time);
                        break;
                    case "CheckEMMC":
                        test_result = tf.CheckEMMC(i, retry_time);
                        break;
                    case "Check_DHCP_MAC":
                        test_result = tf.Check_DHCP_MAC(i, retry_time);
                        break;
                    case "MBFT_GetSweepValue":
                        test_result = tf.MBFT_GetSweepValue(i, retry_time);
                        break;
                    case "Set_DHCP_MAC":
                        test_result = tf.Set_DHCP_MAC(i, retry_time);
                        break;
                    case "BleStart":
                        test_result = tf.BleStart(i, retry_time);
                        break;
                    case "BLE_Connection":
                        test_result = tf.BLE_Connection(i, retry_time);
                        break;
                    case "IQFact_Version":
                        test_result = tf.IQFact_Version(i, retry_time);
                        break;
                    case "RunIQScrip":
                        test_result = tf.RunIQScrip(i, retry_time);
                        break;
                    case "RunIQScrip_RealTime":
                        test_result = tf.RunIQScrip_RealTime(i, retry_time);
                        break;
                    case "ParseIQLog_RealTime_SRF_SWEEP":
                        test_result = tf.ParseIQLog_RealTime_SRF_SWEEP(i, retry_time);
                        break;
                    case "WaitIQ_byKey":
                        test_result = tf.WaitIQ_byKey(i, retry_time);
                        break;
                    case "CheckIQInfo":
                        test_result = tf.CheckIQInfo(i, retry_time);
                        break;
                    case "GetIQItemResult":
                        test_result = tf.GetIQItemResult(i, retry_time);
                        break;
                    case "Delete_CaliData":
                        test_result = tf.Delete_CaliData(i, retry_time);
                        break;
                    case "CheckIQLog":
                        test_result = tf.CheckIQLog(i, retry_time);
                        break;
                    case "CheckIQLog_SRF":
                        test_result = tf.CheckIQLog_SRF(i, retry_time);
                        break;
                    case "CheckIQKey":
                        test_result = tf.CheckIQKey(i, retry_time);
                        break;
                    case "CheckIQKey_RealTime":
                        test_result = tf.CheckIQKey_RealTime(i, retry_time);
                        break;
                    case "CheckIQ_Power":
                        test_result = tf.CheckIQ_Power(i, retry_time);
                        break;
                    case "CheckIQ_EVM":
                        test_result = tf.CheckIQ_EVM(i, retry_time);
                        break;
                    case "CheckIQ_PER":
                        test_result = tf.CheckIQ_PER(i, retry_time);
                        break;
                    case "CheckIQ_PER_SWEEP":
                        test_result = tf.CheckIQ_PER_SWEEP(i, retry_time);
                        break;
                    case "CheckOfdmaPower":
                        test_result = tf.CheckOfdmaPower(i, retry_time);
                        break;
                    case "CheckOfdmaEVM":
                        test_result = tf.CheckOfdmaEVM(i, retry_time);
                        break;
                    case "SendFileCommandToDUT":
                        test_result = tf.SendFileCommandToDUT(i, retry_time);
                        break;
                    case "SendFileCommandToDUT_Ladro":
                        test_result = tf.SendFileCommandToDUT_Ladro(i, retry_time);
                        break;
                    case "SendFileCommandToDUT_Ladro_RTT":
                        test_result = tf.SendFileCommandToDUT_Ladro_RTT(i, retry_time);
                        break;
                    case "SendFileCommandToGolden":
                        test_result = tf.SendFileCommandToGolden(i, retry_time);
                        break;
                    case "WifiTestSetup":
                        test_result = tf.WifiTestSetup(i, retry_time);
                        break;
                    case "LEDTest_Auto":
                        test_result = tf.LEDTest_Auto(i, retry_time);
                        break;
                    case "LEDTest_Manual":
                        test_result = tf.LEDTest_Manual(i, retry_time);
                        break;
                    case "CPUTempAfterBootup":
                        test_result = tf.CPUTempAfterBootup(i, retry_time);
                        break;
                    case "SRF_WiFiTransmitPowerTestTx":
                        test_result = tf.SRF_WiFiTransmitPowerTestTx(i, retry_time);
                        break;
                    case "SRF_WiFiTransmitPowerTestRx":
                        test_result = tf.SRF_WiFiTransmitPowerTestRx(i, retry_time);
                        break;
                    case "SRF_BluetoothTxTest":
                        test_result = tf.SRF_BluetoothTxTest(i, retry_time);
                        break;
                    case "SRF_BluetoothRxTest":
                        test_result = tf.SRF_BluetoothRxTest(i, retry_time);
                        break;
                    case "SRF_WiFiTransmitPowerTestTx_RealTime":
                        test_result = tf.SRF_WiFiTransmitPowerTestTx_RealTime(i, retry_time);
                        break;
                    case "SRF_WiFiTransmitPowerTestTx_RealTime_Golden":
                        test_result = tf.SRF_WiFiTransmitPowerTestTx_RealTime_Golden(i, retry_time);
                        break;
                    case "SRF_WiFiTransmitPowerTestTx_RealTime_Sweep":
                        test_result = tf.SRF_WiFiTransmitPowerTestTx_RealTime_Sweep(i, retry_time);
                        break;
                    case "SRF_WiFiTransmitPowerTestRx_RealTime":
                        test_result = tf.SRF_WiFiTransmitPowerTestRx_RealTime(i, retry_time);
                        break;
                    case "SRF_BluetoothTxTest_RealTime":
                        test_result = tf.SRF_BluetoothTxTest_RealTime(i, retry_time);
                        break;
                    case "SRF_BluetoothRxTest_RealTime":
                        test_result = tf.SRF_BluetoothRxTest_RealTime(i, retry_time);
                        break;
                    case "ParseIQLog":
                        test_result = tf.ParseIQLog(i, retry_time);
                        break;
                    case "ParseIQLog_RealTime":
                        test_result = tf.ParseIQLog_RealTime(i, retry_time);
                        break;
                    case "Check_Calibration_Data":
                        test_result = tf.Check_Calibration_Data(i, retry_time);
                        break;
                    case "CheckCPUTemperature":
                        test_result = tf.CheckCPUTemperature(i);
                        break;
                    case "CheckWifiTemperature":
                        test_result = tf.CheckWifiTemperature(i);
                        break;
                    case "CheckTemperature":
                        test_result = tf.CheckTemperature(i, retry_time);
                        break;
                    case "TempDeltaTest":
                        test_result = tf.TempDeltaTest(i);
                        break;
                    case "CheckWlanfw_fuse":
                        test_result = tf.CheckWlanfw_fuse(i, retry_time);
                        break;
                    case "Wlanfw_fuse_enable":
                        test_result = tf.Wlanfw_fuse_enable(i, retry_time);
                        break;
                    case "BLE_Reset":
                        test_result = tf.BLE_Reset(i, retry_time);
                        break;
                    case "CheckOFDMA_EVT":
                        test_result = tf.CheckOFDMA_EVT(i);
                        break;
                    default:
                        MessageBox.Show("Don't have item " + ListItems[i].ItemDes);
                        Environment.Exit(0);
                        break;
                }

                return test_result;
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
                return false;
            }
            finally
            {

            }
        }

        private bool CheckGoNoGo()
        {
            try
            {
                foreach (ItemInfo ii in ListItems)
                {
                    if (!ii.TestResult)
                    {
                        return false;
                    }
                }
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                return false;
            }
            return true;
        }

        public void AddLog(string log)
        {
            AddLog(log, LogType.LOG);
        }
        public void AddLog(string log, LogType type)
        {
            try
            {
                WriteLogEvent.WaitOne();
                string[] l = log.Trim().Split('\n');
                string start = "";
                string message = "";
                switch (type)
                {
                    case LogType.LOG:
                        start = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " : ";
                        break;
                    case LogType.DUT:
                        start = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " : [Dut] ";
                        break;
                    case LogType.FIXTURE:
                        start = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " : [Fixture] ";
                        break;
                    case LogType.PC:
                        start = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " : [PC] ";
                        break;
                    case LogType.GOLDEN:
                        start = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + " : [Golden] ";
                        break;
                }
                foreach (string s in l)
                {
                    //if (string.IsNullOrEmpty(s.Trim()))
                    //{
                    //    continue;
                    //}
                    message = start + s.Trim() + "\r\n";

                    _formDetail.Addlog(message);

                    if (!string.IsNullOrEmpty(testDUT.mlbsn))
                    {
                        if (!string.IsNullOrEmpty(testDUT.sn))
                        {
                            LogFileName = testDUT.mlbsn + "_" + testDUT.sn + "_" + log_time + ".txt";
                        }
                        else
                        {
                            LogFileName = testDUT.mlbsn + "_" + log_time + ".txt";
                        }

                    }
                    else
                    {
                        LogFileName = "NONE_" + log_time + ".txt";
                    }
                    WriteToFile(LogFilePath + log_time.Substring(0, 10) + "\\" + LogFileName, message, true);
                }

                WriteLogEvent.Set();
            }
            catch
            {

            }
        }

        private void btnDetail_Click(object sender, EventArgs e)
        {

            if (!_formDetail.Visible)
            {
                _formDetail.Show();
            }
            else
            {
                if (_formDetail.WindowState == FormWindowState.Minimized)
                {
                    _formDetail.WindowState = FormWindowState.Normal;
                }
                _formDetail.Activate();
            }
        }

        private void btnTest_Click(object sender, EventArgs e)
        {
            GoldenTest = false;
            btnTest.Enabled = false;
            if (_test != null && _test.IsAlive)
            {
                return;
            }
            _test = new Thread(StartTest);
            _test.IsBackground = true;
            _test.Start();
        }

        private void testTimer_Tick(object sender, EventArgs e)
        {
            testTime++;
            //SetLabelText(lblTestTime, testTime.ToString());
            SetLabelText(lblTestTime, TimeSpan.FromSeconds(testTime).ToString(@"mm\:ss"));
        }

        private bool firstchar = true;
        private void rtbSFCS_KeyDown(object sender, KeyEventArgs e)
        {
            if (firstchar)
            {
                firstchar = false;
                rtbSFCS.Text = "";
            }
            if (e.KeyCode == Keys.Enter)
            {
                firstchar = true;
                if (_status == Status.TESTING)
                {
                    return;
                }
                CheckInput(rtbSFCS.Text.Trim());
            }
        }
        string old_sn = "";
        private void CheckInput(string input)
        {
            GoldenTest = false;
            string sn = input;
            try
            {
                if (_station == "MBLT" || _station == "MBFT")
                {
                    string[] splits = input.Split(',');
                    if (splits.Length == 3)
                    {
                        sn = splits[0];
                    }
                }

                if (SFCSmode == SFCS_mode.ON)
                {
                    if (CheckGolden(sn) && _PN == "Golden")
                    {
                        SetRtbText(rtbSFCS, "OK Golden Test");
                        btnTestMode.Text = "Debug";
                        testmode = TestMode.Debug;
                        GoldenTest = true;
                        testDUT = new DUT();
                        testDUT.mlbsn = GoldenList[sn].mblsn;
                        testDUT.sn = GoldenList[sn].sn;
                        testDUT.ethernetmac = GoldenList[sn].mac;

                        if (_test != null && _test.IsAlive)
                        {
                            return;
                        }

                        btnTest.Enabled = false;
                        _test = new Thread(StartTest);
                        _test.IsBackground = true;
                        _test.Start();
                    }
                    else
                    {
                        ChangeTestMode(TestMode.Production);
                        CheckAmbitVersion();

                        JObject sendtoSFIS = new JObject();

                        sendtoSFIS.Add("SN", sn.ToUpper());
                        sendtoSFIS.Add("PCNAME", PC_NAME);
                        AddLog("UI=>SFIS : " + sendtoSFIS.ToString().Replace("\r\n", ""));
                        string response = SendToSFCS(sfis_connect, sendtoSFIS.ToString());
                        AddLog("SFIS=>UI : " + response);

                        OnSFISAction(response);
                    }
                }
                else
                {
                    JObject sendtoSFIS = new JObject();

                    sendtoSFIS.Add("SN", sn.ToUpper());
                    sendtoSFIS.Add("PCNAME", PC_NAME);
                    sendtoSFIS.Add("MODE", "debug");
                    AddLog("UI=>SFIS : " + sendtoSFIS.ToString().Replace("\r\n", ""));
                    string response = SendToSFCS(sfis_connect, sendtoSFIS.ToString());
                    AddLog("SFIS=>UI : " + response);

                    OnSFISAction(response);
                }

            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
                AddLog(ex.StackTrace);
            }
        }

        private bool CheckGolden(string sn)
        {
            try
            {
                if (GoldenList.ContainsKey(sn.Trim().ToUpper()))
                {
                    return true;
                }
                return false;
            }
            catch (Exception ex)
            {
                AddLog(ex.Message);
            }
            return false;
        }
        private string line = "";
        private void OnSFISAction(string sfis_data)
        {
            try
            {
                line = "";
                SetRtbText(rtbSFCS, sfis_data);
                JObject sfis_response = JObject.Parse(sfis_data);
                string message = sfis_response.GetValue("message").ToString();
                if (sfis_response.GetValue("result").ToString() == "PASS")
                {
                    JObject data = JObject.Parse(sfis_response.GetValue("data").ToString());

                    testDUT = new DUT();

                    if (data.ContainsKey("smode"))
                    {
                        if (Stage_mode != data.GetValue("smode").ToString())
                        {
                            SetLabelText(lblStatus, "Sản phẩm không phải " + Stage_mode);
                            return;
                        }
                    }

                    if (!string.IsNullOrEmpty(_MBLTPN.Trim()))
                    {
                        if (data.ContainsKey("mbltpn"))
                        {
                            if (_MBLTPN != data.GetValue("mbltpn").ToString())
                            {
                                SetLabelText(lblStatus, "Sản phẩm không phải " + _MBLTPN);
                                return;
                            }
                        }
                    }

                    if (data.ContainsKey("sn"))
                    {
                        testDUT.sn = data.GetValue("sn").ToString();
                    }

                    if (data.ContainsKey("line"))
                    {
                        line = data.GetValue("line").ToString();
                    }

                    if (data.ContainsKey("type"))
                    {
                        testDUT.type = data.GetValue("type").ToString();
                    }

                    if (data.ContainsKey("mo"))
                    {
                        Current_MO = data.GetValue("mo").ToString().Trim();
                        AddLog("MO sfis: " + Current_MO);
                        AddLog("MO config: " + _MO);
                        if (!string.IsNullOrEmpty(_MO))
                        {
                            if (!_MO.Contains(Current_MO))
                            {
                                SetLabelText(lblStatus, "Dùng sai chương trình\r\nHãy Autodl lại đúng chương trình !");
                                lblStatus.ForeColor = Color.Black;
                                return;
                            }
                        }

                        testDUT.mo = data.GetValue("mo").ToString();
                    }

                    if (data.ContainsKey("mlbsn"))
                    {
                        testDUT.mlbsn = data.GetValue("mlbsn").ToString();
                        if (testDUT.mlbsn.StartsWith(SNHead))
                        {
                            SetLabelText(lblStatus, "SN không bắt đầu bằng " + SNHead);
                            return;
                        }
                    }
                    if (data.ContainsKey("ip"))
                    {
                        testDUT.IP = data.GetValue("ip").ToString();
                    }
                    if (NSCAN_Flag == "1")
                    {
                        if (!string.IsNullOrEmpty(old_sn) && old_sn.Equals(testDUT.mlbsn))
                        {
                            SetLabelText(lblStatus, "Bản vừa mới FAIL, Đổi bản khác test");
                            return;
                        }
                    }
                    if (data.ContainsKey("ethernetmac"))
                    {
                        testDUT.ethernetmac = data.GetValue("ethernetmac").ToString();
                    }

                    if (_test != null && _test.IsAlive)
                    {
                        //SetLabelText(lblStatus, "SN không bắt đầu bằng " + SNHead);
                        return;
                    }

                    if (_station == "MBFT")
                    {
                        if (MessageBox.Show("Insert DUT to fixture then click OK !") == DialogResult.OK)
                        {
                            _test = new Thread(StartTest);
                            _test.IsBackground = true;
                            _test.Start();
                        }
                    }
                    else
                    {
                        if (NSCAN_Flag == "1")
                        {
                            Thread.Sleep(3000);
                        }
                        _test = new Thread(StartTest);
                        _test.IsBackground = true;
                        _test.Start();
                    }

                    //_test = new Thread(StartTest);
                    //_test.IsBackground = true;
                    //_test.Start();
                }
                else
                {
                    if (message.Contains("go to"))
                    {
                        string status = message.Substring(message.IndexOf("go to") + 5).Trim();
                        status = "Go to " + status;
                        SetLabelText(lblStatus, status);
                        lblStatus.BackColor = Color.DarkOrange;
                    }
                    else
                    {
                        SetLabelText(lblStatus, message);
                        lblStatus.BackColor = Color.DarkOrange;
                    }
                    rtbForcus(rtbSFCS);
                }
            }
            catch (Exception ex)
            {
                AddLog(ex.Message + "\r\n" + ex.StackTrace);
                return;
            }
        }
        private void SetLabelText(Label lb, string text)
        {
            if (lb.InvokeRequired)
            {
                dSetLabelText d = new dSetLabelText(SetLabelText);
                lb.Invoke(d, new object[] { lb, text });
            }
            else
            {
                lb.Text = text;
            }
        }
        private void CheckAmbitVersion()
        {

        }

        private void Form1_Shown(object sender, EventArgs e)
        {
            _formDetail.Hide();
        }

        private void exitToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Environment.Exit(0);
        }

        private void ItemTimer_Tick(object sender, EventArgs e)
        {
            ItemTestTime++;
            _formDetail.UpdateTime(CurrentItem, ItemTestTime);
        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {

        }

        private void rtbSFCS_Click(object sender, EventArgs e)
        {
            rtbSFCS.Text = "";
        }

        public void OpenLog(string type)
        {
            try
            {
                string log_path = "";
                switch (type)
                {
                    case "txt":
                        log_path = LogFilePath + DateTime.Now.ToString("yyyy-MM-dd") + "\\";
                        break;
                    case "ble":
                        log_path = IQ_BLE_Path + "\\log\\";
                        break;
                    case "wifi":
                        log_path = IQ_Wifi_Path + "\\log\\";
                        break;
                }
                Process.Start("explorer.exe", log_path.Replace("\\\\", "\\"));
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void Form1_FormClosed(object sender, FormClosedEventArgs e)
        {
            //if (_station == "MBFT")
            //{
            //    try
            //    {
            //        string received = "";
            //        string error = "";

            //        if (!OpenPort("COM9"))
            //        {
            //            AddLog("Open COM Fail !!!");
            //            if (error != "")
            //            {
            //                AddLog(error);
            //            }
            //            return;
            //        }
            //        AddLog("Open COM9 PASS !!!");
            //        AddLog("outp off", LogType.FIXTURE);
            //        SendCommand("outp off", out received);
            //    }
            //    catch (Exception ex)
            //    {
            //        AddLog(ex.Message);
            //        AddLog(ex.StackTrace);
            //    }
            //    finally
            //    {
            //        ClosePort();
            //    }
            //}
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
                AddLog("Lỗi mở cổng COM: " + ex.Message);
                return false;
            }
        }

        public bool SendCommand(string command, out string response)
        {
            response = string.Empty;

            if (serialPort == null || !serialPort.IsOpen)
            {
                AddLog("Cổng COM chưa được mở.");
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
        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (_station == "MBFT")
            {
                try
                {
                    string received = "";
                    string error = "";

                    if (!OpenPort("COM9"))
                    {
                        MessageBox.Show("Open COM Fail !!!");
                        if (error != "")
                        {
                            AddLog(error);
                        }
                        e.Cancel = true;
                    }
                    AddLog("Open COM9 PASS !!!");
                    AddLog("outp off", LogType.FIXTURE);
                    SendCommand("outp off", out received);

                }
                catch (Exception ex)
                {
                    AddLog(ex.Message);
                    AddLog(ex.StackTrace);
                }
                finally
                {
                    ClosePort();
                }
            }
            if (isLockScreenShowing)
            {
                // Ngăn chặn đóng form chính khi form lockscreen đang hiển thị
                e.Cancel = true;
            }
        }
        private void UpdateYR()
        {
            double total = total_pass_qty + total_fail_qty;
            lblInput.Text = total.ToString();
            lblPass1.Text = total_pass_qty.ToString();
            lblFail1.Text = total_fail_qty.ToString();
            double yr = 0;
            if (total_pass_qty > 0)
            {
                yr = Math.Round(((total_pass_qty / total) * 100), 2);
                lblYR1.Text = yr.ToString() + "%";
            }
            else
            {
                lblYR1.Text = yr.ToString() + "%";
            }
            if (yr < 90)
            {
                gbYR.BackColor = Color.Tomato;
            }
            if (90 < yr && yr < 95)
            {
                gbYR.BackColor = Color.Yellow;
            }
            if (yr > 95)
            {
                gbYR.BackColor = Color.Lime;
            }
        }
        private void lblStatus_MouseDown(object sender, MouseEventArgs e)
        {
            //double total = total_pass_qty + total_fail_qty;
            //lblpass.Text = "Pass : " + total_pass_qty;
            //lblpass.BackColor = lblStatus.BackColor;
            //lblpass.Visible = true;
            //lblfail.Text = "Fail : " + total_fail_qty;
            //lblfail.BackColor = lblStatus.BackColor;
            //lblfail.Visible = true;
            //lbltotal.Text = "Total : " + total;
            //lbltotal.BackColor = lblStatus.BackColor;
            //lbltotal.Visible = true;

            //if (total_pass_qty > 0) 
            //{
            //    double yr = Math.Round(((total_pass_qty / total) * 100),2);
            //    lblyr.Text = "YR : " + yr + "%";
            //}
            //else
            //{
            //    lblyr.Text = "YR : 0%";
            //}
            //lblyr.BackColor = lblStatus.BackColor;
            //lblyr.Visible = true;
        }

        private void lblStatus_MouseUp(object sender, MouseEventArgs e)
        {
        }

        private void lblyr_Click(object sender, EventArgs e)
        {

        }
        private void gdconfig()
        {
            try
            {
                AddLog("********** Connect Iperf server Tool **********");
                cl.Connect(Iperf_IP.Trim(), 9999);
                Thread.Sleep(500);
                AddLog("Waitting to config golden compeleted..");
                cl.WriteLineAndGetReply("gd_config", TimeSpan.FromSeconds(100));
                if (iperf_datare.Contains("PASS"))
                {
                    AddLog("Config Golden done..");
                }
                else
                {
                    AddLog(iperf_datare);
                }
                cl.Disconnect();
            }
            catch (Exception ex)
            {
                AddLog("Connect Iperf exception : " + ex.Message);
                return;
            }
        }
        private void configGoldenToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (Iperf_sv_flag == 1)
            {
                Thread config = new Thread(delegate ()
                {
                    gdconfig();
                });
                config.IsBackground = true;
                config.Start();
            }
        }

        private void panel2_MouseDown(object sender, MouseEventArgs e)
        {
            tlpTPvalue.Visible = true;
        }

        private void panel2_MouseUp(object sender, MouseEventArgs e)
        {
            tlpTPvalue.Visible = false;
        }

        private void btnTestMode_Click(object sender, EventArgs e)
        {

        }

        private void failedListToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(fail_list))
            {
                MessageBox.Show("No Fail till now !");
            }
            else
            {
                MessageBox.Show(fail_list);
            }
        }

        private void lblStatus_Click(object sender, EventArgs e)
        {

        }

        private void OpenfixtureToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Thread open = new Thread(openFixture);
            open.IsBackground = true;
            open.Start();
        }

        private void closeFixtureToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Thread close = new Thread(closeFixture);
            close.IsBackground = true;
            close.Start();
        }

        private void openFixture()
        {
            if (_station == "RTT" || _station == "MBFT")
            {
                if (_status != Status.TESTING)
                {
                    try
                    {
                        string error = "";
                        string received = "";
                        if (!fix.Open("COM5", "9600", ref error))
                        {
                            MessageBox.Show("Open Fixture ( COM5 ) Fail !!\r\n" + error);
                            return;
                        }
                        if (!fix.SendAndCheck("power_off", "power_off_ok", ref received, ref error, 20, 1))
                        {
                            MessageBox.Show(received);
                            return;
                        }
                        AddLog(received, LogType.FIXTURE);
                        if (!fix.SendAndCheck("OPEN", "OK", ref received, ref error, 20, 1))
                        {
                            MessageBox.Show(received);
                            return;
                        }
                        AddLog(received, LogType.FIXTURE);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message);
                        return;
                    }
                    finally
                    {
                        fix.Close();
                    }
                }
            }
            if (_station == "SRF")
            {
                if (_status != Status.TESTING)
                {
                    try
                    {
                        string error = "";
                        string received = "";
                        if (!fix.Open("COM5", "115200", ref error))
                        {
                            MessageBox.Show("Open Fixture ( COM5 ) Fail !!\r\n" + error);
                            return;
                        }
                        if (!fix.SendAndCheck("AT+TESTEND%", "OK", ref received, ref error, 20, 1))
                        {
                            MessageBox.Show(received);
                            return;
                        }
                        AddLog(received, LogType.FIXTURE);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message);
                        return;
                    }
                    finally
                    {
                        fix.Close();
                    }
                }
            }
        }
        private void closeFixture()
        {
            if (_station == "RTT" || _station == "MBFT")
            {
                if (_status != Status.TESTING)
                {
                    try
                    {
                        string error = "";
                        string received = "";
                        if (!fix.Open("COM5", "9600", ref error))
                        {
                            MessageBox.Show("Open Fixture ( COM5 ) Fail !!\r\n" + error);
                            return;
                        }
                        if (!fix.SendAndCheck("CLOSE", "CLOSE_OK", ref received, ref error, 20, 1))
                        {
                            MessageBox.Show(received);
                            return;
                        }
                        AddLog(received, LogType.FIXTURE);
                        if (!fix.SendAndCheck("power_on", "power_on_ok", ref received, ref error, 20, 1))
                        {
                            MessageBox.Show(received);
                            return;
                        }
                        AddLog(received, LogType.FIXTURE);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message);
                        return;
                    }
                    finally
                    {
                        fix.Close();
                    }
                }
            }
            if (_station == "SRF")
            {
                if (_status != Status.TESTING)
                {
                    try
                    {
                        string error = "";
                        string received = "";
                        if (!fix.Open("COM5", "115200", ref error))
                        {
                            MessageBox.Show("Open Fixture ( COM5 ) Fail !!\r\n" + error);
                            return;
                        }
                        if (!fix.SendAndCheck("AT+TESTSTART%", "OK", ref received, ref error, 20, 1))
                        {
                            MessageBox.Show(received);
                            return;
                        }
                        AddLog(received, LogType.FIXTURE);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message);
                        return;
                    }
                    finally
                    {
                        fix.Close();
                    }
                }
            }
        }

        private void chbsavepathloss_CheckedChanged(object sender, EventArgs e)
        {

        }
        private bool isCableFormOpened = false;
        private Cable cb;
        private void cableToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (!isCableFormOpened)
            {
                cb = new Cable();
                cb.FormClosed += (s, args) => isCableFormOpened = false;
                cb.Show();
                cb.Focus();
                //cb.TopMost = true;
                isCableFormOpened = true;
            }
        }
        private bool isSwitchIPFormOpened = false;
        private Switch_IP sw;
        private void switchIPToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (!isSwitchIPFormOpened)
            {
                sw = new Switch_IP();
                sw.FormClosed += (s, args) => isSwitchIPFormOpened = false;
                sw.Show();
                sw.Focus();
                //cb.TopMost = true;
                isSwitchIPFormOpened = true;
            }
        }

        private void networkConnectionToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Process.Start("explorer.exe", "shell:::{7007ACC7-3202-11D1-AAD2-00805FC1270E}");
        }
    }
}

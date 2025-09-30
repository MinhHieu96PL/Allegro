using Newtonsoft.Json.Linq;
using Sona;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ATSTemplate
{
    public partial class Switch_IP : Form
    {
        private DOS dos = new DOS();
        private Telnet telnet = new Telnet();
        private Form1 ats;
        public Switch_IP()
        {
            InitializeComponent();
            telnet.DataReceived += Telnet_DataReceived;
        }
        private void Telnet_DataReceived(object sender, MyEventArgs e)
        {
            ats.AddLog(e.Received, LogType.DUT);
        }
        private void txtIP_Leave(object sender, EventArgs e)
        {
            if (txtIP.Text == "")
            {
                txtIP.Text = "Target IP";
                txtIP.ForeColor = Color.Gray;
            }
        }

        private void txtIP_Enter(object sender, EventArgs e)
        {
            if (txtIP.Text == "Target IP")
            {
                txtIP.Text = "";
                txtIP.ForeColor = Color.Black;
            }
        }

        private void txtCurrentIP_11_Leave(object sender, EventArgs e)
        {
            if (txtCurrentIP_11.Text == "")
            {
                txtCurrentIP_11.Text = "Current IP";
                txtCurrentIP_11.ForeColor = Color.Gray;
            }
        }

        private void txtCurrentIP_11_Enter(object sender, EventArgs e)
        {
            if (txtCurrentIP_11.Text == "Current IP")
            {
                txtCurrentIP_11.Text = "";
                txtCurrentIP_11.ForeColor = Color.Black;
            }
        }

        private void txtCurrentIP_another_Enter(object sender, EventArgs e)
        {
            if (txtCurrentIP_another.Text == "Current IP")
            {
                txtCurrentIP_another.Text = "";
                txtCurrentIP_another.ForeColor = Color.Black;
            }
        }

        private void txtCurrentIP_another_Leave(object sender, EventArgs e)
        {
            if (txtCurrentIP_another.Text == "")
            {
                txtCurrentIP_another.Text = "Current IP";
                txtCurrentIP_another.ForeColor = Color.Gray;
            }
        }

        private void btnSetIP_11_Click(object sender, EventArgs e)
        {
            try
            {
                string rec = "";
                if (!dos.PingA(txtCurrentIP_11.Text.Trim(), 50, ref rec))
                {
                    ats.AddLog($"Can't ping to {txtCurrentIP_11.Text.Trim()}");
                    return;
                }
                if (!telnet.LoginTelnet(txtCurrentIP_11.Text.Trim(), "23", "", "", "root@eero-test:/#"))
                {
                    if (!telnet.LoginTelnet(txtCurrentIP_11.Text.Trim(), "23", "", "", "root@eero-test:/#"))
                    {
                        ats.AddLog($"Telnet to {txtCurrentIP_11.Text.Trim()} FAIL !!!");
                        return;
                    }
                }
                if (!telnet.SendAndCheck("uci set network.lan.ipaddr=192.168.1.1", "root@eero-test:/#", ref rec, 20))
                {
                    if (!telnet.SendAndCheck("uci set network.lan.ipaddr=192.168.1.1", "root@eero-test:/#", ref rec, 20))
                    {
                        ats.AddLog("Send command1 FAIL !");
                        return;
                    }
                }
                if (!telnet.SendAndCheck("uci set network.lan.netmask=255.255.255.0", "root@eero-test:/#", ref rec, 20))
                {
                    if (!telnet.SendAndCheck("uci set network.lan.netmask=255.255.255.0", "root@eero-test:/#", ref rec, 20))
                    {
                        ats.AddLog("Send command2 FAIL !");
                        return;
                    }
                }
                if (!telnet.SendAndCheck("uci commit network", "root@eero-test:/#", ref rec, 20))
                {
                    if (!telnet.SendAndCheck("uci commit network", "root@eero-test:/#", ref rec, 20))
                    {
                        ats.AddLog("Send command3 FAIL !");
                        return;
                    }
                }
                Thread.Sleep(3000);
                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref rec, 2))
                {
                }
                ats.AddLog("DONE");
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
            }
        }

        private void btnSetIP_another_Click(object sender, EventArgs e)
        {
            try
            {
                string rec = "";
                if (!dos.PingA(txtCurrentIP_another.Text.Trim(), 50, ref rec))
                {
                    ats.AddLog($"Can't ping to {txtCurrentIP_another.Text.Trim()}");
                    return;
                }
                if (!telnet.LoginTelnet(txtCurrentIP_another.Text.Trim(), "23", "", "", "root@eero-test:/#"))
                {
                    if (!telnet.LoginTelnet(txtCurrentIP_another.Text.Trim(), "23", "", "", "root@eero-test:/#"))
                    {
                        ats.AddLog($"Telnet to {txtCurrentIP_another.Text.Trim()} FAIL !!!");
                        return;
                    }
                }
                if (!telnet.SendAndCheck($"uci set network.lan.ipaddr={txtIP.Text.Trim()}", "root@eero-test:/#", ref rec, 20))
                {
                    if (!telnet.SendAndCheck($"uci set network.lan.ipaddr={txtIP.Text.Trim()}", "root@eero-test:/#", ref rec, 20))
                    {
                        ats.AddLog("Send command1 FAIL !");
                        return;
                    }
                }
                if (!telnet.SendAndCheck("uci set network.lan.netmask=255.0.0.0", "root@eero-test:/#", ref rec, 20))
                {
                    if (!telnet.SendAndCheck("uci set network.lan.netmask=255.0.0.0", "root@eero-test:/#", ref rec, 20))
                    {
                        ats.AddLog("Send command2 FAIL !");
                        return;
                    }
                }
                if (!telnet.SendAndCheck("uci commit network", "root@eero-test:/#", ref rec, 20))
                {
                    if (!telnet.SendAndCheck("uci commit network", "root@eero-test:/#", ref rec, 20))
                    {
                        ats.AddLog("Send command3 FAIL !");
                        return;
                    }
                }
                Thread.Sleep(3000);
                if (!telnet.SendAndCheck("/etc/init.d/network restart", "####", ref rec, 2))
                {
                }
                ats.AddLog("DONE");
            }
            catch (Exception ex)
            {
                ats.AddLog(ex.Message);
            }
        }

        private void txtSN_Search_Leave(object sender, EventArgs e)
        {
            if (txtSN_Search.Text == "")
            {
                txtSN_Search.Text = "SN";
                txtSN_Search.ForeColor = Color.Gray;
            }
        }

        private void txtSN_Search_Enter(object sender, EventArgs e)
        {
            if (txtSN_Search.Text == "SN")
            {
                txtSN_Search.Text = "";
                txtSN_Search.ForeColor = Color.Black;
            }
        }
        private string SendToSFCS(string url, string message)
        {
            string rs = "";
            try
            {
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
            return rs;
        }
        string getIP = "http://10.90.4.82/GET_IP_API/getIPAPI";

        private void getIP_API()
        {
            try
            {
                string sn_input = txtSN_Search.Text.ToUpper().Trim();
                JObject getIP_content = new JObject();

                getIP_content.Add("serial_number", sn_input);
                getIP_content.Add("database_name", "SFO");

                string getIP_response = SendToSFCS(getIP, getIP_content.ToString());

                JObject getIP_data = JObject.Parse(getIP_response);
                string result = getIP_data.GetValue("result").ToString();

                if (result == "ok")
                {
                    JArray dataArray = (JArray)getIP_data["data"];
                    foreach (JObject dataObj in dataArray)
                    {
                        string sn = (string)dataObj["SHIPPING_SN"];
                        string station = (string)dataObj["WIP_GROUP"];
                        string ip = (string)dataObj["MAC1"];

                        this.Invoke((MethodInvoker)delegate
                        {
                            if (string.IsNullOrEmpty(sn))
                            {
                                txtsn.Text = "Null";
                            }
                            else
                            {
                                txtsn.Text = sn;
                            }
                            if (string.IsNullOrEmpty(station))
                            {
                                txtStation.Text = "Null";
                            }
                            else
                            {
                                txtStation.Text = station;
                            }
                            if (string.IsNullOrEmpty(ip))
                            {
                                txtSearchIP.Text = "Null";
                            }
                            else
                            {
                                txtSearchIP.Text = ip;
                            }
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        private void btnSearch_Click(object sender, EventArgs e)
        {
            Thread getIP = new Thread(getIP_API);
            getIP.Start();
        }

        private void Switch_IP_Load(object sender, EventArgs e)
        {
            dos = new DOS();
            telnet = new Telnet();
            ats = new Form1();
        }
    }
}

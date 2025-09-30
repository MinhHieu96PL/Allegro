using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Forms;
using System.IO;
using System.IO.Ports;
using System.Threading;
using System.Management;
using System.Text.RegularExpressions;

namespace ATSTemplate
{
    public class AutoScan
    {
        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        public delegate void ts_scan_get_data_fun(ref byte pParam, [MarshalAs(UnmanagedType.LPArray, SizeConst = 8000)] byte[] pBuf, int uiBufLen);

        [UnmanagedFunctionPointer(CallingConvention.Cdecl)]
        public delegate void ts_scan_state_fun(ref byte pParam, byte ucState);

        [DllImport("C++_hidpos_dll.dll", CallingConvention = CallingConvention.Cdecl)]
        private extern static int ts_scan_init();

        [DllImport("C++_hidpos_dll.dll", CallingConvention = CallingConvention.Cdecl)]
        private extern static IntPtr ts_scan_get_version();

        [DllImport("C++_hidpos_dll.dll", CallingConvention = CallingConvention.Cdecl)]
        private extern static int ts_scan_get_product_name(ref byte pBuf, int uiBufLen);

        [DllImport("C++_hidpos_dll.dll", CallingConvention = CallingConvention.Cdecl)]
        private extern static int ts_scan_state_fun_register(ref byte pParam, ts_scan_state_fun fStateFun);

        [DllImport("C++_hidpos_dll.dll", CallingConvention = CallingConvention.Cdecl)]
        private extern static byte ts_scan_get_product_type();

        [DllImport("C++_hidpos_dll.dll", CallingConvention = CallingConvention.Cdecl)]
        private extern static int ts_scan_decode_start();

        [DllImport("C++_hidpos_dll.dll", CallingConvention = CallingConvention.Cdecl)]
        private extern static int ts_scan_get_data_fun_register(ref byte pParam, ts_scan_get_data_fun fGetDataFun);

        private ts_scan_get_data_fun fScanGetDataFun;
        private ts_scan_state_fun fScanStateFun;

        private Form1 ats;
        public int stage = -1;
        public string product_name = "";
        public string scan_content = "";
        public AutoScan(Form1 _ats)
        {
            this.ats = _ats;
        }
        private void my_scan_decode_data(ref byte pParam, byte[] pBuf, int uiBufLen)
        {
            scan_content = "";
            int tlen = pBuf.Length;
            Console.WriteLine("len:{0}", tlen);
            byte[] tBuf = new byte[uiBufLen];

            for (int i = 0; i < uiBufLen; i++)
            {
                tBuf[i] = pBuf[i];
            }

            scan_content = System.Text.Encoding.Default.GetString(tBuf);
            ats.AddLog("scan data len: " + uiBufLen + ", content : " + scan_content);
        }

        private void my_scan_state(ref byte pParam, byte ucState)
        {
            stage = ucState;

            if (1 == ucState)
            {
                byte[] byBuf = new byte[30];
                int iRetLen;

                iRetLen = ts_scan_get_product_name(ref byBuf[0], byBuf.Length);
                if (iRetLen > 0)
                    product_name = System.Text.Encoding.Default.GetString(byBuf, 0, iRetLen);
            }
        }

        public bool InitScanner()
        {
            try
            {
                byte[] Nop1 = new byte[16];
                fScanGetDataFun = my_scan_decode_data;
                ts_scan_get_data_fun_register(ref Nop1[0], fScanGetDataFun);

                byte[] Nop2 = new byte[16];
                fScanStateFun = my_scan_state;
                ts_scan_state_fun_register(ref Nop2[0], fScanStateFun);

                ts_scan_init();

                IntPtr pVer = ts_scan_get_version();
                string strVer = Marshal.PtrToStringAnsi(pVer);
                byte Type = ts_scan_get_product_type();
                ats.AddLog("Scan Stage : "+stage + ", Product Name : "+product_name + ", ts scan ver : " + strVer + " [" + Type + "]");
                if(stage == 1)
                {
                    return true;
                }
                else
                {
                    return false;
                }
            }
            catch(Exception ex)
            {
                ats.AddLog("Init Scanner Exception : " + ex.Message);
                return false;
            }
        }
        public void Scan()
        {
            scan_content = "";
            ts_scan_decode_start();
        }
    }
}

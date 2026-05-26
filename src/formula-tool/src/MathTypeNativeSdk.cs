using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Windows.Forms;

namespace MTSDKDN
{
    // Minimal interop declarations for a user-installed MathType/MT6.dll.
    // This project does not redistribute MathType SDK source or binaries.
    [StructLayout(LayoutKind.Sequential)]
    public struct MTAPI_DIMS
    {
        public int baseline;
        public int left;
        public int top;
        public int right;
        public int bottom;
    }

    public static class MathTypeReturnValue
    {
        public const short mtOK = 0;
    }

    public static class MTApiStartValues
    {
        public const short mtinitLAUNCH_AS_NEEDED = 0;
    }

    public static class MTXFormSetTranslator
    {
        public const short mtxfmTRANSL_INC_NAME = 1;
        public const short mtxfmTRANSL_INC_DATA = 2;
    }

    public static class MTXFormEqn
    {
        public const short mtxfmCLIPBOARD = -2;
        public const short mtxfmLOCAL = -3;

        public const short mtxfmMTEF = 4;
        public const short mtxfmTEXT = 7;
    }

    public static class ClipboardFormats
    {
        public const string cfMML = "MathML";
    }

    public sealed class MathTypeSDK
    {
        private static readonly MathTypeSDK instance = new MathTypeSDK();

        private MathTypeSDK()
        {
        }

        public static MathTypeSDK Instance
        {
            get { return instance; }
        }

        [DllImport("MT6.dll", CharSet = CharSet.Auto, PreserveSig = true, ExactSpelling = true, SetLastError = true)]
        private static extern int MTAPIConnect(short mtStart, short timeout);

        [DllImport("MT6.dll", CharSet = CharSet.Auto, PreserveSig = true, ExactSpelling = true, SetLastError = true)]
        private static extern int MTAPIDisconnect();

        [DllImport("MT6.dll", CharSet = CharSet.Auto, PreserveSig = true, ExactSpelling = true, SetLastError = true)]
        private static extern int MTXFormReset();

        [DllImport("MT6.dll", CharSet = CharSet.Auto, PreserveSig = true, ExactSpelling = true, SetLastError = true)]
        private static extern int MTXFormSetTranslator(ushort options, [MarshalAs(UnmanagedType.LPStr)] string transName);

        [DllImport("MT6.dll", EntryPoint = "MTXFormEqn", ExactSpelling = false)]
        private static extern int MTXFormEqn(
            short src,
            short srcFmt,
            byte[] srcData,
            int srcDataLen,
            short dst,
            short dstFmt,
            System.Text.StringBuilder dstData,
            int dstDataLen,
            [MarshalAs(UnmanagedType.LPStr)] string dstPath,
            ref MTAPI_DIMS dims);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, ExactSpelling = true, SetLastError = true)]
        public static extern IntPtr GlobalLock(HandleRef handle);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, ExactSpelling = true, SetLastError = true)]
        public static extern bool GlobalUnlock(HandleRef handle);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, ExactSpelling = true, SetLastError = true)]
        public static extern int GlobalSize(HandleRef handle);

        [DllImport("ole32.dll", PreserveSig = true)]
        private static extern uint CoCreateInstance(
            ref Guid clsid,
            [MarshalAs(UnmanagedType.IUnknown)] object inner,
            uint context,
            ref Guid iid,
            [MarshalAs(UnmanagedType.IUnknown)] out object instance);

        public int MTAPIConnectMgn(short mtStart, short timeout)
        {
            return MTAPIConnect(mtStart, timeout);
        }

        public int MTAPIDisconnectMgn()
        {
            return MTAPIDisconnect();
        }

        public int MTXFormResetMgn()
        {
            return MTXFormReset();
        }

        public int MTXFormSetTranslatorMgn(ushort options, string transName)
        {
            return MTXFormSetTranslator(options, transName);
        }

        public int MTXFormEqnMgn(
            short src,
            short srcFmt,
            byte[] srcData,
            int srcDataLen,
            short dst,
            short dstFmt,
            System.Text.StringBuilder dstData,
            int dstDataLen,
            string dstPath,
            ref MTAPI_DIMS dims)
        {
            return MTXFormEqn(src, srcFmt, srcData, srcDataLen, dst, dstFmt, dstData, dstDataLen, dstPath, ref dims);
        }

        public static System.Runtime.InteropServices.ComTypes.IDataObject getIDataObject()
        {
            const uint clsctxInprocServer = 4;
            Guid mathTypeDataObjectClsid = new Guid("0002CE03-0000-0000-C000-000000000046");
            Guid iUnknown = new Guid("00000000-0000-0000-C000-000000000046");
            object instance;
            uint result = CoCreateInstance(ref mathTypeDataObjectClsid, null, clsctxInprocServer, ref iUnknown, out instance);
            if (result != 0)
            {
                return null;
            }
            return instance as System.Runtime.InteropServices.ComTypes.IDataObject;
        }
    }
}

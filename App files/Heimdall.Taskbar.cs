using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace Heimdall
{
    public static class Taskbar
    {
        private const string AppId = "VonD.Heimdall.Desktop";
        private static readonly Guid AppProperties = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");

        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        private struct PropertyKey
        {
            public Guid Format;
            public uint Id;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PropertyValue
        {
            public ushort Type;
            public ushort Reserved1, Reserved2, Reserved3;
            public IntPtr String;
            private IntPtr UnionPadding;
        }

        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IPropertyStore
        {
            void GetCount(out uint count);
            void GetAt(uint index, out PropertyKey key);
            void GetValue(ref PropertyKey key, out PropertyValue value);
            void SetValue(ref PropertyKey key, ref PropertyValue value);
            void Commit();
        }

        [DllImport("shell32.dll")]
        private static extern int SHGetPropertyStoreForWindow(IntPtr window, ref Guid iid, out IPropertyStore store);

        public static void SetWindow(IntPtr window, string command, string iconFile)
        {
            Guid iid = typeof(IPropertyStore).GUID;
            IPropertyStore store;
            Marshal.ThrowExceptionForHR(SHGetPropertyStoreForWindow(window, ref iid, out store));
            try
            {
                // Set relaunch properties before publishing the ID so the shell reads them together.
                SetString(store, 2, command);
                SetString(store, 3, iconFile + ",0");
                SetString(store, 4, "Heimdall");
                SetString(store, 5, AppId);
            }
            finally { Marshal.ReleaseComObject(store); }
        }

        public static void SetShortcut(string path)
        {
            var shellLinkType = Type.GetTypeFromCLSID(new Guid("00021401-0000-0000-C000-000000000046"));
            object shellLink = Activator.CreateInstance(shellLinkType);
            try
            {
                var file = (IPersistFile)shellLink;
                file.Load(path, 2);
                var store = (IPropertyStore)shellLink;
                SetString(store, 5, AppId);
                store.Commit();
                file.Save(path, true);
            }
            finally { Marshal.ReleaseComObject(shellLink); }
        }

        private static void SetString(IPropertyStore store, uint id, string text)
        {
            var key = new PropertyKey { Format = AppProperties, Id = id };
            var value = new PropertyValue { Type = 31, String = Marshal.StringToCoTaskMemUni(text) };
            try { store.SetValue(ref key, ref value); }
            finally { Marshal.FreeCoTaskMem(value.String); }
        }
    }
}

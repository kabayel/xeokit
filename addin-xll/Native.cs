// Win32 imports used by the add-in.
using System;
using System.Runtime.InteropServices;

namespace KTechAddons
{
    internal static class Native
    {
        [DllImport("kernel32", CharSet = CharSet.Unicode, SetLastError = true)]
        internal static extern IntPtr LoadLibrary(string path);
    }
}

// Small Windows helpers for the Office Custom Installer window. Compiled into the .exe;
// office-installer.ps1 loads it with Add-Type when started on its own.
using System;
using System.Runtime.InteropServices;

namespace OfficeCustomInstaller
{
    // dark / light window title bar (Windows 10 2004+ and Windows 11; ignored elsewhere)
    public static class WinTheme
    {
        [DllImport("dwmapi.dll")]
        static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
        public static void SetDarkTitleBar(IntPtr hwnd, bool dark)
        {
            int v = dark ? 1 : 0;
            if (DwmSetWindowAttribute(hwnd, 20, ref v, 4) != 0) DwmSetWindowAttribute(hwnd, 19, ref v, 4);
        }
    }
}

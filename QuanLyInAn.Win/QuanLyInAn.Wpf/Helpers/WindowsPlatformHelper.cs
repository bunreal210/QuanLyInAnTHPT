using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Interop;

namespace QuanLyInAn.Wpf.Helpers;

public static class WindowsPlatformHelper
{
    private const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;
    private const int DWMWA_WINDOW_CORNER_PREFERENCE = 33;
    private const int DWMWA_BORDER_COLOR = 34;
    private const int DWMWA_CAPTION_COLOR = 35;
    private const int DWMWA_TEXT_COLOR = 36;
    private const int DWMWCP_ROUND = 2;
    private const int SW_RESTORE = 9;

    public static bool IsWindows11OrGreater =>
        OperatingSystem.IsWindowsVersionAtLeast(10, 0, 22000);

    public static string OsDescription =>
        IsWindows11OrGreater
            ? $"Windows 11 (Build {Environment.OSVersion.Version.Build})"
            : $"Windows {Environment.OSVersion.Version.Major} (Build {Environment.OSVersion.Version.Build})";

    [DllImport("dwmapi.dll", PreserveSig = true)]
    private static extern int DwmSetWindowAttribute(
        nint hwnd,
        int attr,
        ref int attrValue,
        int attrSize);

    private delegate bool EnumWindowsProc(nint hwnd, nint lParam);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, nint lParam);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(nint hwnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(nint hwnd, StringBuilder lpString, int nMaxCount);

    [DllImport("user32.dll")]
    private static extern int GetWindowTextLength(nint hwnd);

    [DllImport("user32.dll")]
    private static extern bool IsIconic(nint hwnd);

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(nint hwnd, int nCmdShow);

    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(nint hwnd);

    public static void ApplyNativeChrome(Window window)
    {
        if (window == null) return;

        void Apply(nint hwnd)
        {
            if (hwnd == nint.Zero) return;
            try
            {
                // Force light title bar on Win 10/11 even when OS Dark Mode is enabled
                int lightMode = 0;
                _ = DwmSetWindowAttribute(hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, ref lightMode, sizeof(int));

                // Windows 11 native Fluent caption, text, border, and rounded corners
                if (IsWindows11OrGreater)
                {
                    int roundCorners = DWMWCP_ROUND;
                    _ = DwmSetWindowAttribute(hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, ref roundCorners, sizeof(int));

                    int captionWhite = 0x00FFFFFF;   // #FFFFFF (COLORREF BGR)
                    _ = DwmSetWindowAttribute(hwnd, DWMWA_CAPTION_COLOR, ref captionWhite, sizeof(int));

                    int textSlate = 0x002A170F;      // #0F172A (COLORREF BGR)
                    _ = DwmSetWindowAttribute(hwnd, DWMWA_TEXT_COLOR, ref textSlate, sizeof(int));

                    int borderSubtle = 0x00E1D5CB;   // #CBD5E1 (COLORREF BGR)
                    _ = DwmSetWindowAttribute(hwnd, DWMWA_BORDER_COLOR, ref borderSubtle, sizeof(int));
                }
            }
            catch
            {
                // Safely ignore on older Win 10 builds or environments where DWM attributes are unavailable
            }
        }

        var existingHandle = new WindowInteropHelper(window).Handle;
        if (existingHandle != nint.Zero)
        {
            Apply(existingHandle);
        }
        else
        {
            window.SourceInitialized += (_, _) => Apply(new WindowInteropHelper(window).Handle);
        }
    }

    public static void FitWindowToWorkArea(
        Window window,
        double preferredWidth,
        double preferredHeight,
        bool autoMaximizeOnCompactScreen = false)
    {
        if (window == null) return;

        var workArea = SystemParameters.WorkArea;
        if (workArea.Width <= 0 || workArea.Height <= 0)
            return;

        double maxW = Math.Max(320, workArea.Width - 24);
        double maxH = Math.Max(240, workArea.Height - 24);

        window.MinWidth = Math.Min(window.MinWidth, maxW);
        window.MinHeight = Math.Min(window.MinHeight, maxH);

        window.Width = Math.Min(preferredWidth, Math.Max(window.MinWidth, maxW));
        window.Height = Math.Min(preferredHeight, Math.Max(window.MinHeight, maxH));

        window.Left = workArea.Left + Math.Max(0, (workArea.Width - window.Width) / 2);
        window.Top = workArea.Top + Math.Max(0, (workArea.Height - window.Height) / 2);

        if (autoMaximizeOnCompactScreen && (workArea.Width < 1320 || workArea.Height < 760))
        {
            window.WindowState = WindowState.Maximized;
        }
    }

    public static bool TryFocusExistingInstance(string windowTitlePrefix)
    {
        if (string.IsNullOrWhiteSpace(windowTitlePrefix))
            return false;

        nint found = nint.Zero;
        EnumWindows((hwnd, _) =>
        {
            if (!IsWindowVisible(hwnd))
                return true;

            int len = GetWindowTextLength(hwnd);
            if (len <= 0)
                return true;

            var sb = new StringBuilder(len + 1);
            _ = GetWindowText(hwnd, sb, sb.Capacity);
            string title = sb.ToString();
            if (title.StartsWith(windowTitlePrefix, StringComparison.OrdinalIgnoreCase))
            {
                found = hwnd;
                return false;
            }
            return true;
        }, nint.Zero);

        if (found == nint.Zero)
            return false;

        if (IsIconic(found))
            _ = ShowWindow(found, SW_RESTORE);
        _ = SetForegroundWindow(found);
        return true;
    }
}

using System.Collections.Concurrent;
using System.Diagnostics;
using System.Drawing.Printing;
using System.IO;
using System.Printing;
using System.Printing.Interop;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Services;

/// <summary>
/// Port 1-1 cua app/services/win_driver.py + PrintDlgW trong printer.py:
/// - Doc nang luc phan cung thuc te qua DeviceCapabilitiesW & GetPrinterW
/// - Quan ly cau truc nhi phan DEVMODEW (bao toan 100% dmDriverExtra cua hang)
/// - Mo Printing Preferences chinh chu (DocumentPropertiesW) & Native Windows Print Dialog (PrintDlgW)
/// - Dong co in Windows Driver GDI (CreateDCW + StartDocW + StretchDIBits)
/// </summary>
public sealed class WinDriverService
{
    private readonly PdfProcessingService _pdfService;
    private readonly ConcurrentDictionary<string, PrinterCapabilities> _capsCache = new(StringComparer.OrdinalIgnoreCase);

    // DEVMODE flags
    private const int DM_COPY = 2;
    private const int DM_PROMPT = 4;
    private const int DM_MODIFY = 8;
    private const int DM_IN_BUFFER = DM_MODIFY;
    private const int DM_IN_PROMPT = DM_PROMPT;
    private const int DM_OUT_BUFFER = DM_COPY;

    private const uint DM_ORIENTATION = 0x00000001;
    private const uint DM_PAPERSIZE = 0x00000002;
    private const uint DM_PAPERLENGTH = 0x00000004;
    private const uint DM_PAPERWIDTH = 0x00000008;
    private const uint DM_SCALE = 0x00000010;
    private const uint DM_COPIES = 0x00000100;
    private const uint DM_DEFAULTSOURCE = 0x00000200;
    private const uint DM_PRINTQUALITY = 0x00000400;
    private const uint DM_COLOR = 0x00000800;
    private const uint DM_DUPLEX = 0x00001000;
    private const uint DM_YRESOLUTION = 0x00002000;
    private const uint DM_COLLATE = 0x00008000;
    private const uint DM_FORMNAME = 0x00010000;
    private const uint DM_MEDIATYPE = 0x02000000;

    // DeviceCapabilities indices
    private const ushort DC_PAPERS = 2;
    private const ushort DC_PAPERSIZE = 3;
    private const ushort DC_BINS = 6;
    private const ushort DC_DUPLEX = 7;
    private const ushort DC_EXTRA = 9;
    private const ushort DC_BINNAMES = 12;
    private const ushort DC_ENUMRESOLUTIONS = 13;
    private const ushort DC_PAPERNAMES = 16;
    private const ushort DC_COPIES = 18;
    private const ushort DC_COLLATE = 22;
    private const ushort DC_STAPLE = 30;
    private const ushort DC_COLORDEVICE = 32;
    private const ushort DC_MEDIATYPENAMES = 34;
    private const ushort DC_MEDIATYPES = 35;

    private const short DMDUP_SIMPLEX = 1;
    private const short DMDUP_VERTICAL = 2;
    private const short DMDUP_HORIZONTAL = 3;
    private const short DMCOLOR_MONOCHROME = 1;
    private const short DMCOLOR_COLOR = 2;
    private const short DMORIENT_PORTRAIT = 1;
    private const short DMORIENT_LANDSCAPE = 2;
    private const short DMCOLLATE_FALSE = 0;
    private const short DMCOLLATE_TRUE = 1;

    private const int LOGPIXELSX = 88;
    private const int LOGPIXELSY = 90;
    private const int HORZRES = 8;
    private const int VERTRES = 10;
    private const int PHYSICALWIDTH = 110;
    private const int PHYSICALHEIGHT = 111;
    private const int PHYSICALOFFSETX = 112;
    private const int PHYSICALOFFSETY = 113;

    private const int HALFTONE = 4;
    private const uint DIB_RGB_COLORS = 0;
    private const uint SRCCOPY = 0x00CC0020;
    private const uint BI_RGB = 0;
    private const int IDOK = 1;

    private static readonly (uint Flag, string Label)[] PrinterStatusFlags =
    [
        (0x00000001, "Tạm dừng"),
        (0x00000002, "Lỗi"),
        (0x00000004, "Đang xóa lệnh"),
        (0x00000008, "Kẹt giấy"),
        (0x00000010, "Hết giấy"),
        (0x00000020, "Chờ nạp giấy thủ công"),
        (0x00000040, "Sự cố khay giấy"),
        (0x00000080, "Ngoại tuyến (Offline)"),
        (0x00000100, "Đang truyền dữ liệu"),
        (0x00000200, "Đang bận"),
        (0x00000400, "Đang in"),
        (0x00000800, "Khay ra đầy"),
        (0x00001000, "Không khả dụng"),
        (0x00002000, "Đang chờ"),
        (0x00004000, "Đang xử lý"),
        (0x00008000, "Đang khởi động"),
        (0x00010000, "Đang làm nóng"),
        (0x00020000, "Sắp hết mực"),
        (0x00040000, "Hết mực"),
        (0x00080000, "Trang bị lỗi"),
        (0x00100000, "Lỗi người dùng"),
        (0x00200000, "Hết bộ nhớ"),
        (0x00400000, "Cửa máy đang mở")
    ];

    private static readonly string[] PhysicalPrinterKeywords =
    [
        "ricoh", "konica", "canon", "hp", "brother", "epson", "bizhub", "xerox", "kyocera", "sharp", "toshiba"
    ];

    public WinDriverService(PdfProcessingService pdfService)
    {
        _pdfService = pdfService;
    }

    public void InvalidateCapsCache(string? printerName = null)
    {
        if (!string.IsNullOrWhiteSpace(printerName))
            _capsCache.TryRemove(printerName, out _);
        else
            _capsCache.Clear();
    }

    public static string GetPrinterStatusText(uint statusCode)
    {
        if (statusCode == 0)
            return "Sẵn sàng";
        var labels = PrinterStatusFlags.Where(f => (statusCode & f.Flag) != 0).Select(f => f.Label).ToList();
        return labels.Count > 0 ? string.Join(", ", labels) : $"Mã trạng thái {statusCode}";
    }

    public List<WindowsPrinterInfo> ListWindowsPrinters(bool forceRefresh = false)
    {
        if (forceRefresh)
            InvalidateCapsCache();

        var list = new List<WindowsPrinterInfo>();
        string defaultPrinter = GetDefaultPrinterName();

        try
        {
            foreach (string name in PrinterSettings.InstalledPrinters)
            {
                bool supportsColor = false;
                bool supportsDuplex = true;
                try
                {
                    var ps = new PrinterSettings { PrinterName = name };
                    supportsColor = ps.SupportsColor;
                    supportsDuplex = ps.CanDuplex;
                }
                catch { }

                list.Add(new WindowsPrinterInfo
                {
                    WindowsName = name,
                    DisplayName = name,
                    IsDefault = string.Equals(name, defaultPrinter, StringComparison.OrdinalIgnoreCase),
                    SupportsColor = supportsColor,
                    SupportsDuplex = supportsDuplex
                });
            }
        }
        catch { }

        return list
            .OrderByDescending(p => PhysicalPrinterKeywords.Any(k => p.WindowsName.Contains(k, StringComparison.OrdinalIgnoreCase)))
            .ThenByDescending(p => p.IsDefault)
            .ThenBy(p => p.DisplayName, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    public static string GetDefaultPrinterName()
    {
        try
        {
            int len = 256;
            var sb = new StringBuilder(len);
            if (GetDefaultPrinter(sb, ref len))
                return sb.ToString();
        }
        catch { }
        return string.Empty;
    }

    public byte[]? GetDefaultDevModeBytes(string printerName)
    {
        if (string.IsNullOrWhiteSpace(printerName))
            return null;

        // 1. Prefer user's saved Windows Printing Preferences via PrintTicketConverter (accurate on V3 & V4 drivers)
        try
        {
            using var server = new LocalPrintServer();
            using var queue = server.GetPrintQueue(printerName);
            using var conv = new PrintTicketConverter(printerName, queue.ClientPrintSchemaVersion);
            byte[]? ptDm = conv.ConvertPrintTicketToDevMode(queue.UserPrintTicket, BaseDevModeType.UserDefault);
            if (ptDm is { Length: > 0 } && ptDm.Length >= Marshal.SizeOf<DEVMODEW>())
                return ptDm;
        }
        catch { }

        if (!OpenPrinter(printerName, out nint hPrinter, nint.Zero))
            return null;

        try
        {
            // 2. Fallback: PRINTER_INFO_2.pDevMode (system/saved printer defaults)
            GetPrinter(hPrinter, 2, nint.Zero, 0, out int needed);
            if (needed > 0)
            {
                nint pInfo = Marshal.AllocHGlobal(needed);
                try
                {
                    if (GetPrinter(hPrinter, 2, pInfo, needed, out _))
                    {
                        var info = Marshal.PtrToStructure<PRINTER_INFO_2>(pInfo);
                        if (info.pDevMode != nint.Zero)
                        {
                            var dmHead = Marshal.PtrToStructure<DEVMODEW>(info.pDevMode);
                            int total = dmHead.dmSize + dmHead.dmDriverExtra;
                            if (total >= Marshal.SizeOf<DEVMODEW>())
                            {
                                byte[] saved = new byte[total];
                                Marshal.Copy(info.pDevMode, saved, 0, total);
                                return saved;
                            }
                        }
                    }
                }
                finally
                {
                    Marshal.FreeHGlobal(pInfo);
                }
            }

            // 3. Fallback: DocumentProperties(DM_OUT_BUFFER) driver default
            int size = DocumentProperties(nint.Zero, hPrinter, printerName, nint.Zero, nint.Zero, 0);
            if (size <= 0)
                return null;

            nint buf = Marshal.AllocHGlobal(size);
            try
            {
                int ret = DocumentProperties(nint.Zero, hPrinter, printerName, buf, nint.Zero, DM_OUT_BUFFER);
                if (ret == IDOK)
                {
                    byte[] bytes = new byte[size];
                    Marshal.Copy(buf, bytes, 0, size);
                    return bytes;
                }
                return null;
            }
            finally
            {
                Marshal.FreeHGlobal(buf);
            }
        }
        catch
        {
            return null;
        }
        finally
        {
            ClosePrinter(hPrinter);
        }
    }

    public PrinterCapabilities GetPrinterCapabilities(string printerName, bool forceRefresh = false)
    {
        if (string.IsNullOrWhiteSpace(printerName))
            return new PrinterCapabilities();

        if (!forceRefresh && _capsCache.TryGetValue(printerName, out var cached))
            return cached;

        string driverName = "";
        string portName = "";
        uint statusCode = 0;
        int jobsCount = 0;
        string comment = "";
        string location = "";

        if (OpenPrinter(printerName, out nint hPrinter, nint.Zero))
        {
            try
            {
                GetPrinter(hPrinter, 2, nint.Zero, 0, out int needed);
                if (needed > 0)
                {
                    nint pInfo = Marshal.AllocHGlobal(needed);
                    try
                    {
                        if (GetPrinter(hPrinter, 2, pInfo, needed, out _))
                        {
                            var info = Marshal.PtrToStructure<PRINTER_INFO_2>(pInfo);
                            driverName = info.pDriverName ?? "";
                            portName = info.pPortName ?? "";
                            statusCode = info.Status;
                            jobsCount = (int)info.cJobs;
                            comment = info.pComment ?? "";
                            location = info.pLocation ?? "";
                        }
                    }
                    finally
                    {
                        Marshal.FreeHGlobal(pInfo);
                    }
                }
            }
            catch { }
            finally
            {
                ClosePrinter(hPrinter);
            }
        }

        short[] paperCodes = QueryWordArray(printerName, portName, DC_PAPERS);
        string[] paperNames = QueryStringArray(printerName, portName, DC_PAPERNAMES, 64);
        (double W, double H)[] paperSizes = QueryPoints(printerName, portName, DC_PAPERSIZE);

        var papers = new List<DriverPaperInfo>();
        for (int i = 0; i < paperCodes.Length; i++)
        {
            string name = i < paperNames.Length ? paperNames[i] : $"Paper #{paperCodes[i]}";
            var (wMm, hMm) = i < paperSizes.Length ? paperSizes[i] : (0.0, 0.0);
            papers.Add(new DriverPaperInfo
            {
                Code = paperCodes[i],
                Name = name,
                Canonical = TextHelper.NormalizePaperName(name),
                WidthMm = wMm,
                HeightMm = hMm
            });
        }

        short[] binCodes = QueryWordArray(printerName, portName, DC_BINS);
        string[] binNames = QueryStringArray(printerName, portName, DC_BINNAMES, 24);
        var bins = new List<DriverBinInfo>();
        for (int i = 0; i < binCodes.Length; i++)
        {
            bins.Add(new DriverBinInfo
            {
                Code = binCodes[i],
                Name = i < binNames.Length ? binNames[i] : $"Tray #{binCodes[i]}"
            });
        }

        uint[] mediaCodes = QueryDwordArray(printerName, portName, DC_MEDIATYPES);
        string[] mediaNames = QueryStringArray(printerName, portName, DC_MEDIATYPENAMES, 64);
        var mediaTypes = new List<DriverMediaTypeInfo>();
        for (int i = 0; i < mediaCodes.Length; i++)
        {
            mediaTypes.Add(new DriverMediaTypeInfo
            {
                Code = unchecked((int)mediaCodes[i]),
                Name = i < mediaNames.Length ? mediaNames[i] : $"Media #{mediaCodes[i]}"
            });
        }

        var resolutions = QueryResolutions(printerName, portName);
        bool duplexSupported = QueryDword(printerName, portName, DC_DUPLEX, 0) > 0;
        bool colorSupported = QueryDword(printerName, portName, DC_COLORDEVICE, 0) > 0;
        bool stapleSupported = QueryDword(printerName, portName, DC_STAPLE, 0) > 0;
        bool collateSupported = QueryDword(printerName, portName, DC_COLLATE, 0) > 0;
        int maxCopies = Math.Max(1, (int)QueryDword(printerName, portName, DC_COPIES, 1));
        int dmExtraSize = (int)QueryDword(printerName, portName, DC_EXTRA, 0);

        byte[]? defaultDm = GetDefaultDevModeBytes(printerName);
        if (!stapleSupported)
            stapleSupported = CheckPrintTicketStapleSupported(printerName);
        var caps = new PrinterCapabilities
        {
            PrinterName = printerName,
            DriverName = driverName,
            PortName = portName,
            StatusCode = unchecked((int)statusCode),
            StatusText = GetPrinterStatusText(statusCode),
            JobsCount = jobsCount,
            Comment = comment,
            Location = location,
            Papers = papers,
            Bins = bins,
            MediaTypes = mediaTypes,
            Resolutions = resolutions,
            DuplexSupported = duplexSupported,
            ColorSupported = colorSupported,
            StapleSupported = stapleSupported,
            CollateSupported = collateSupported,
            MaxCopies = maxCopies,
            DmExtraSize = dmExtraSize,
            DefaultDevModeBytes = defaultDm
        };
        if (defaultDm != null)
        {
            caps.DefaultParsed = ParseDevModeBytes(defaultDm, caps);
            caps.DefaultParsed.Staple = ReadStapleFromDevMode(printerName, defaultDm);
        }

        _capsCache[printerName] = caps;
        return caps;
    }

    public static string SerializeDevMode(byte[]? dmBytes)
        => dmBytes is { Length: > 0 } ? Convert.ToBase64String(dmBytes) : string.Empty;

    public static byte[]? DeserializeDevMode(string? b64)
    {
        if (string.IsNullOrWhiteSpace(b64))
            return null;
        try { return Convert.FromBase64String(b64); }
        catch { return null; }
    }

    public static ParsedDevModeInfo ParseDevModeBytes(byte[]? dmBytes, PrinterCapabilities? caps = null)
    {
        int structSize = Marshal.SizeOf<DEVMODEW>();
        if (dmBytes == null || dmBytes.Length < structSize)
            return new ParsedDevModeInfo();

        DEVMODEW dm = BytesToStruct<DEVMODEW>(dmBytes);
        int duplexVal = dm.dmDuplex switch
        {
            DMDUP_VERTICAL => 1,
            DMDUP_HORIZONTAL => 2,
            _ => 0
        };
        int colorVal = dm.dmColor == DMCOLOR_COLOR ? 1 : 0;
        string orientVal = dm.dmOrientation == DMORIENT_LANDSCAPE ? "landscape" : "portrait";
        bool collateVal = dm.dmCollate == DMCOLLATE_TRUE;
        int paperCode = dm.dmPaperSize;
        int trayCode = dm.dmDefaultSource;
        int mediaCode = unchecked((int)dm.dmMediaType);
        int dpiVal = dm.dmPrintQuality > 0 ? dm.dmPrintQuality : 0;

        string paperName = (dm.dmFormName ?? "").Trim();
        string binName = "";
        string mediaName = "";

        if (caps != null)
        {
            var p = caps.Papers.FirstOrDefault(x => x.Code == paperCode);
            if (p != null) paperName = p.Name;
            var b = caps.Bins.FirstOrDefault(x => x.Code == trayCode);
            if (b != null) binName = b.Name;
            var m = caps.MediaTypes.FirstOrDefault(x => x.Code == mediaCode);
            if (m != null) mediaName = m.Name;
        }

        if (string.IsNullOrWhiteSpace(paperName))
        {
            paperName = paperCode switch
            {
                8 => "A3",
                9 => "A4",
                11 => "A5",
                1 => "Letter",
                5 => "Legal",
                12 => "B4",
                13 => "B5",
                _ => "A4"
            };
        }

        return new ParsedDevModeInfo
        {
            DeviceName = (dm.dmDeviceName ?? "").Trim(),
            DmSize = dm.dmSize,
            DriverExtraSize = dm.dmDriverExtra,
            TotalBytes = dmBytes.Length,
            Orientation = orientVal,
            PaperCode = paperCode,
            PaperName = paperName,
            CanonicalPaper = TextHelper.NormalizePaperName(paperName),
            Scale = dm.dmScale > 0 ? dm.dmScale : 100,
            Copies = Math.Max(1, (int)dm.dmCopies),
            TrayCode = trayCode,
            BinName = binName,
            ResolutionDpi = dpiVal,
            YResolution = dm.dmYResolution > 0 ? dm.dmYResolution : dpiVal,
            Color = colorVal,
            Duplex = duplexVal,
            Collate = collateVal,
            MediaType = mediaCode,
            MediaTypeName = mediaName
        };
    }

    public byte[]? EnsureValidDevModeForPrinter(string printerName, byte[]? dmBytes)
    {
        byte[]? defaultDm = GetDefaultDevModeBytes(printerName);
        if (defaultDm == null)
            return dmBytes;

        int structSize = Marshal.SizeOf<DEVMODEW>();
        if (dmBytes == null || dmBytes.Length < structSize || dmBytes.Length != defaultDm.Length)
            return defaultDm;

        var dm = BytesToStruct<DEVMODEW>(dmBytes);
        var dmDef = BytesToStruct<DEVMODEW>(defaultDm);
        if (dm.dmSize != dmDef.dmSize || dm.dmDriverExtra != dmDef.dmDriverExtra)
            return defaultDm;

        return dmBytes;
    }

    public bool HasCustomDriverExtra(string printerName, byte[]? dmBytes)
    {
        if (string.IsNullOrWhiteSpace(printerName) || dmBytes == null)
            return false;

        byte[]? defaultDm = GetDefaultDevModeBytes(printerName);
        if (defaultDm == null || dmBytes.Length != defaultDm.Length)
            return false;

        var dm = BytesToStruct<DEVMODEW>(dmBytes);
        int offset = dm.dmSize;
        if (offset <= 0 || offset >= dmBytes.Length)
            return false;

        return !dmBytes.AsSpan(offset).SequenceEqual(defaultDm.AsSpan(offset));
    }

    public byte[]? UpdateDevModeBytes(string printerName, byte[]? baseDmBytes, DevModeOverrides? overrides = null)
    {
        if (string.IsNullOrWhiteSpace(printerName))
            return null;

        byte[]? validDm = EnsureValidDevModeForPrinter(printerName, baseDmBytes);
        if (validDm == null)
            return null;

        byte[] workBuf = (byte[])validDm.Clone();

        // Check if this is a V4 driver (embedded PrintTicket XML inside dmDriverExtra)
        bool isV4Driver = IsV4DevMode(workBuf);

        // Apply Staple (and V4 PrintTicket settings) BEFORE public DEVMODEW overrides so vendor dmDriverExtra stays valid
        if (overrides != null && (overrides.Staple.HasValue || isV4Driver))
        {
            workBuf = ApplyPrintTicketOverrides(printerName, workBuf, overrides, isV4Driver);
        }

        if (overrides != null)
        {
            DEVMODEW dm = BytesToStruct<DEVMODEW>(workBuf);

            if (overrides.Orientation is "portrait" or "landscape")
            {
                dm.dmOrientation = overrides.Orientation == "landscape" ? DMORIENT_LANDSCAPE : DMORIENT_PORTRAIT;
                dm.dmFields |= DM_ORIENTATION;
            }
            if (overrides.PaperCode is > 0)
            {
                // Clear conflicting custom-length/width/formname flags so the driver honors dmPaperSize
                dm.dmFields &= ~(DM_PAPERLENGTH | DM_PAPERWIDTH | DM_FORMNAME);
                dm.dmPaperLength = 0;
                dm.dmPaperWidth = 0;
                dm.dmPaperSize = (short)overrides.PaperCode.Value;
                dm.dmFields |= DM_PAPERSIZE;
            }
            if (!string.IsNullOrWhiteSpace(overrides.FormName))
            {
                dm.dmFormName = overrides.FormName.Length > 31 ? overrides.FormName[..31] : overrides.FormName;
                dm.dmFields |= DM_FORMNAME;
            }
            if (overrides.Copies is > 0)
            {
                dm.dmCopies = (short)Math.Max(1, overrides.Copies.Value);
                dm.dmFields |= DM_COPIES;
            }
            if (overrides.TrayCode is > 0)
            {
                dm.dmDefaultSource = (short)overrides.TrayCode.Value;
                dm.dmFields |= DM_DEFAULTSOURCE;
            }
            if (overrides.ResolutionDpi is > 0)
            {
                short dpi = (short)overrides.ResolutionDpi.Value;
                dm.dmPrintQuality = dpi;
                dm.dmYResolution = dpi;
                dm.dmFields |= DM_PRINTQUALITY | DM_YRESOLUTION;
            }
            if (overrides.Color.HasValue)
            {
                dm.dmColor = overrides.Color.Value == 1 ? DMCOLOR_COLOR : DMCOLOR_MONOCHROME;
                dm.dmFields |= DM_COLOR;
            }
            if (overrides.Duplex.HasValue)
            {
                dm.dmDuplex = overrides.Duplex.Value switch
                {
                    1 => DMDUP_VERTICAL,
                    2 => DMDUP_HORIZONTAL,
                    _ => DMDUP_SIMPLEX
                };
                dm.dmFields |= DM_DUPLEX;
            }
            if (overrides.Collate.HasValue)
            {
                dm.dmCollate = overrides.Collate.Value ? DMCOLLATE_TRUE : DMCOLLATE_FALSE;
                dm.dmFields |= DM_COLLATE;
            }
            if (overrides.MediaType is > 0)
            {
                dm.dmMediaType = unchecked((uint)overrides.MediaType.Value);
                dm.dmFields |= DM_MEDIATYPE;
            }
            if (overrides.Scale is > 0)
            {
                dm.dmScale = (short)overrides.Scale.Value;
                dm.dmFields |= DM_SCALE;
            }

            WriteStructToBytes(dm, workBuf);
        }

        if (!OpenPrinter(printerName, out nint hPrinter, nint.Zero))
            return workBuf;

        try
        {
            nint inPtr = Marshal.AllocHGlobal(workBuf.Length);
            nint outPtr = Marshal.AllocHGlobal(workBuf.Length);
            try
            {
                Marshal.Copy(workBuf, 0, inPtr, workBuf.Length);
                int ret = DocumentProperties(nint.Zero, hPrinter, printerName, outPtr, inPtr, DM_IN_BUFFER | DM_OUT_BUFFER);
                if (ret == IDOK)
                {
                    byte[] reconciled = new byte[workBuf.Length];
                    Marshal.Copy(outPtr, reconciled, 0, reconciled.Length);
                    return reconciled;
                }
                return workBuf;
            }
            finally
            {
                Marshal.FreeHGlobal(inPtr);
                Marshal.FreeHGlobal(outPtr);
            }
        }
        catch
        {
            return workBuf;
        }
        finally
        {
            ClosePrinter(hPrinter);
        }
    }

    public string FormatDriverSummary(string printerName, byte[]? dmBytes, PrinterCapabilities? caps = null)
    {
        if (dmBytes == null)
            return "Mặc định Driver";

        var parsed = ParseDevModeBytes(dmBytes, caps);
        var parts = new List<string>
        {
            !string.IsNullOrEmpty(parsed.CanonicalPaper) ? parsed.CanonicalPaper : parsed.PaperName,
            parsed.Color == 1 ? "Màu" : "Đen trắng",
            parsed.Duplex == 1 ? "2 mặt dài" : (parsed.Duplex == 2 ? "2 mặt ngắn" : "1 mặt")
        };
        if (!string.IsNullOrEmpty(parsed.BinName)) parts.Add($"Khay: {parsed.BinName}");
        if (!string.IsNullOrEmpty(parsed.MediaTypeName)) parts.Add(parsed.MediaTypeName);
        if (parsed.ResolutionDpi > 0) parts.Add($"{parsed.ResolutionDpi} dpi");
        int stapleVal = parsed.Staple > 0 ? parsed.Staple : ReadStapleFromDevMode(printerName, dmBytes);
        if (stapleVal > 0)
            parts.Add(stapleVal == 1 ? "1 ghim góc" : (stapleVal == 2 ? "2 ghim gáy" : "Ghim giữa"));
        if (HasCustomDriverExtra(printerName, dmBytes)) parts.Add("✨ Finisher/Driver nâng cao");
        return string.Join(" | ", parts);
    }

    public DevModeDialogResult? OpenDriverPreferencesModal(string printerName, nint parentHwnd = 0, byte[]? currentDmBytes = null)
    {
        if (string.IsNullOrWhiteSpace(printerName))
            return null;

        var caps = GetPrinterCapabilities(printerName);
        byte[]? inBytes = EnsureValidDevModeForPrinter(printerName, currentDmBytes);
        if (inBytes == null)
            return null;

        if (!OpenPrinter(printerName, out nint hPrinter, nint.Zero))
            return null;

        try
        {
            nint inPtr = Marshal.AllocHGlobal(inBytes.Length);
            nint outPtr = Marshal.AllocHGlobal(inBytes.Length);
            try
            {
                Marshal.Copy(inBytes, 0, inPtr, inBytes.Length);
                int ret = DocumentProperties(parentHwnd, hPrinter, printerName, outPtr, inPtr, DM_IN_BUFFER | DM_IN_PROMPT | DM_OUT_BUFFER);
                if (ret != IDOK)
                    return null;

                byte[] newBytes = new byte[inBytes.Length];
                Marshal.Copy(outPtr, newBytes, 0, newBytes.Length);
                var parsed = ParseDevModeBytes(newBytes, caps);
                parsed.Staple = ReadStapleFromDevMode(printerName, newBytes);
                bool customExtra = HasCustomDriverExtra(printerName, newBytes);

                return new DevModeDialogResult
                {
                    DevModeBytes = newBytes,
                    DevModeB64 = SerializeDevMode(newBytes),
                    Parsed = parsed,
                    DriverExtraModified = customExtra,
                    Summary = FormatDriverSummary(printerName, newBytes, caps)
                };
            }
            finally
            {
                Marshal.FreeHGlobal(inPtr);
                Marshal.FreeHGlobal(outPtr);
            }
        }
        catch
        {
            return null;
        }
        finally
        {
            ClosePrinter(hPrinter);
        }
    }

    public static bool OpenPrinterDeviceSettings(string printerName)
    {
        if (string.IsNullOrWhiteSpace(printerName)) return false;
        try
        {
            Process.Start(new ProcessStartInfo("rundll32.exe", $"printui.dll,PrintUIEntry /p /n \"{printerName}\"") { UseShellExecute = true });
            return true;
        }
        catch { return false; }
    }

    public static bool OpenPrinterQueue(string printerName)
    {
        if (string.IsNullOrWhiteSpace(printerName)) return false;
        try
        {
            Process.Start(new ProcessStartInfo("rundll32.exe", $"printui.dll,PrintUIEntry /o /n \"{printerName}\"") { UseShellExecute = true });
            return true;
        }
        catch { return false; }
    }

    public NativePrintDialogResult? ShowNativeWindowsPrintDialog(
        nint parentHwnd,
        string? currentPrinter = null,
        int currentCopies = 1,
        int currentDuplex = 1,
        int currentColor = 0,
        string currentPaper = "A4",
        int totalPages = 1,
        byte[]? currentDevModeBytes = null)
    {
        var pd = new PRINTDLGW
        {
            lStructSize = (uint)Marshal.SizeOf<PRINTDLGW>(),
            hwndOwner = parentHwnd,
            Flags = 0x00000000 | 0x00040000 | 0x00100000 | 0x00000004, // PD_ALLPAGES | PD_USEDEVMODECOPIESANDCOLLATE | PD_HIDEPRINTTOFILE | PD_NOSELECTION
            nMinPage = 1,
            nMaxPage = (ushort)Math.Max(1, totalPages),
            nFromPage = 1,
            nToPage = (ushort)Math.Max(1, totalPages),
            nCopies = (ushort)Math.Max(1, currentCopies)
        };

        if (!string.IsNullOrWhiteSpace(currentPrinter))
        {
            pd.hDevNames = MakeNativeDevNames(currentPrinter);
            pd.hDevMode = MakeNativeDevModeFull(currentPrinter, currentCopies, currentDuplex, currentColor, currentPaper, currentDevModeBytes);
        }

        try
        {
            if (!PrintDlg(ref pd))
                return null;

            string chosenPrinter = currentPrinter ?? "";
            if (pd.hDevNames != nint.Zero)
            {
                nint pNames = GlobalLock(pd.hDevNames);
                if (pNames != nint.Zero)
                {
                    try
                    {
                        var dn = Marshal.PtrToStructure<DEVNAMES>(pNames);
                        chosenPrinter = Marshal.PtrToStringUni(pNames + dn.wDeviceOffset * 2) ?? chosenPrinter;
                    }
                    finally
                    {
                        GlobalUnlock(pd.hDevNames);
                    }
                }
            }

            var caps = !string.IsNullOrWhiteSpace(chosenPrinter) ? GetPrinterCapabilities(chosenPrinter) : null;
            byte[]? dmBytesOut = null;
            int chosenCopies = Math.Max(1, (int)pd.nCopies);
            ParsedDevModeInfo parsed = new();

            if (pd.hDevMode != nint.Zero)
            {
                nint pMode = GlobalLock(pd.hDevMode);
                if (pMode != nint.Zero)
                {
                    try
                    {
                        var dmHead = Marshal.PtrToStructure<DEVMODEW>(pMode);
                        int expectedSize = dmHead.dmSize + dmHead.dmDriverExtra;
                        int allocSize = (int)GlobalSize(pd.hDevMode);
                        int copySize = expectedSize > 0 ? Math.Min(expectedSize, allocSize) : allocSize;
                        if (copySize >= Marshal.SizeOf<DEVMODEW>())
                        {
                            dmBytesOut = new byte[copySize];
                            Marshal.Copy(pMode, dmBytesOut, 0, copySize);
                            parsed = ParseDevModeBytes(dmBytesOut, caps);
                            parsed.Staple = ReadStapleFromDevMode(chosenPrinter, dmBytesOut);
                            if (parsed.Copies > 0)
                                chosenCopies = parsed.Copies;
                        }
                    }
                    finally
                    {
                        GlobalUnlock(pd.hDevMode);
                    }
                }
            }

            string pageRange = "";
            if ((pd.Flags & 0x00000002) != 0) // PD_PAGENUMS
            {
                int fromP = Math.Max(1, (int)pd.nFromPage);
                int toP = Math.Min(Math.Max(1, totalPages), (int)pd.nToPage);
                pageRange = $"{fromP}-{toP}";
            }

            return new NativePrintDialogResult
            {
                PrinterName = chosenPrinter,
                Copies = chosenCopies,
                Duplex = parsed.Duplex,
                Color = parsed.Color,
                Paper = !string.IsNullOrEmpty(parsed.CanonicalPaper) ? parsed.CanonicalPaper : currentPaper,
                PaperName = !string.IsNullOrEmpty(parsed.PaperName) ? parsed.PaperName : currentPaper,
                PaperCode = parsed.PaperCode,
                TrayCode = parsed.TrayCode,
                BinName = parsed.BinName,
                MediaType = parsed.MediaType,
                MediaTypeName = parsed.MediaTypeName,
                ResolutionDpi = parsed.ResolutionDpi,
                Orientation = !string.IsNullOrEmpty(parsed.Orientation) ? parsed.Orientation : "auto",
                Collate = parsed.Collate,
                Staple = parsed.Staple,
                PageRange = pageRange,
                DevModeBytes = dmBytesOut,
                DevModeB64 = SerializeDevMode(dmBytesOut),
                DriverSummary = dmBytesOut != null ? FormatDriverSummary(chosenPrinter, dmBytesOut, caps) : ""
            };
        }
        finally
        {
            if (pd.hDevNames != nint.Zero) GlobalFree(pd.hDevNames);
            if (pd.hDevMode != nint.Zero) GlobalFree(pd.hDevMode);
        }
    }

    public GdiPrintResult PrintPdfViaGdi(
        string printerName,
        string pdfPath,
        byte[]? devModeBytes = null,
        DevModeOverrides? overrides = null,
        string docTitle = "QuanLyInAn Document",
        string scaleMode = "fit",
        int scalePercent = 100,
        string orientationMode = "auto",
        int renderDpi = 300,
        int copies = 1,
        bool collate = true,
        CancellationToken cancellationToken = default,
        Action<int, int>? onPageProgress = null)
    {
        if (string.IsNullOrWhiteSpace(printerName))
            return new GdiPrintResult { Success = false, Error = "Chưa chọn máy in." };
        if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
            return new GdiPrintResult { Success = false, Error = $"Không tìm thấy file PDF cần in: {pdfPath}" };

        var caps = GetPrinterCapabilities(printerName);
        int maxHwCopies = Math.Max(1, caps.MaxCopies);
        copies = Math.Max(1, copies);

        int hwCopies = maxHwCopies >= copies ? copies : 1;
        int swLoops = hwCopies == copies ? 1 : copies;

        var merged = overrides ?? new DevModeOverrides();
        merged.Copies = hwCopies;
        merged.Collate = collate;
        merged.Scale = 100; // App handles fit/shrink/actual/custom scaling in GDI so prevent driver double-scaling
        if (orientationMode is "portrait" or "landscape")
        {
            merged.Orientation = orientationMode;
        }
        else if (string.IsNullOrWhiteSpace(merged.Orientation))
        {
            // Match sheet orientation to the document's first page so duplex flips along the correct edge
            var (firstW, firstH) = _pdfService.GetPageSizePoints(pdfPath, 0);
            merged.Orientation = firstW > firstH ? "landscape" : "portrait";
        }

        byte[]? finalDm = UpdateDevModeBytes(printerName, devModeBytes, merged);
        if (finalDm == null)
            return new GdiPrintResult { Success = false, Error = $"Không thể khởi tạo cấu hình DEVMODE cho máy in '{printerName}'." };

        // Verify whether the driver accepted dmCopies; if clamped/ignored, fall back to software copy loops
        if (copies > 1 && hwCopies > 1)
        {
            var verifiedDm = ParseDevModeBytes(finalDm, caps);
            if (verifiedDm.Copies < hwCopies)
            {
                hwCopies = 1;
                swLoops = copies;
                merged.Copies = 1;
                finalDm = UpdateDevModeBytes(printerName, devModeBytes, merged) ?? finalDm;
            }
        }

        bool forceMonochromePixels = merged.Color == 0;

        nint dmPtr = Marshal.AllocHGlobal(finalDm.Length);
        Marshal.Copy(finalDm, 0, dmPtr, finalDm.Length);
        nint hdc;
        try
        {
            hdc = CreateDC("WINSPOOL", printerName, null, dmPtr);
        }
        finally
        {
            Marshal.FreeHGlobal(dmPtr);
        }

        if (hdc == nint.Zero)
        {
            int err = Marshal.GetLastWin32Error();
            return new GdiPrintResult { Success = false, Error = $"Không thể mở kết nối GDI tới máy in '{printerName}' (Mã lỗi Win32: {err})." };
        }

        bool docStarted = false;
        int pagesSent = 0;

        try
        {
            int dpiX = Math.Max(72, GetDeviceCaps(hdc, LOGPIXELSX));
            int dpiY = Math.Max(72, GetDeviceCaps(hdc, LOGPIXELSY));
            int horzRes = Math.Max(100, GetDeviceCaps(hdc, HORZRES));
            int vertRes = Math.Max(100, GetDeviceCaps(hdc, VERTRES));
            int physW = Math.Max(horzRes, GetDeviceCaps(hdc, PHYSICALWIDTH));
            int physH = Math.Max(vertRes, GetDeviceCaps(hdc, PHYSICALHEIGHT));
            int offX = Math.Max(0, GetDeviceCaps(hdc, PHYSICALOFFSETX));
            int offY = Math.Max(0, GetDeviceCaps(hdc, PHYSICALOFFSETY));

            var di = new DOCINFOW
            {
                cbSize = Marshal.SizeOf<DOCINFOW>(),
                lpszDocName = (docTitle ?? "QuanLyInAn").Length > 250 ? docTitle![..250] : docTitle,
                lpszOutput = null,
                lpszDatatype = null,
                fwType = 0
            };

            if (StartDoc(hdc, ref di) <= 0)
            {
                int err = Marshal.GetLastWin32Error();
                return new GdiPrintResult { Success = false, Error = $"StartDocW thất bại cho máy in '{printerName}' (Mã lỗi Win32: {err})." };
            }
            docStarted = true;

            int totalPages = _pdfService.GetPageCount(pdfPath);
            if (totalPages <= 0)
            {
                AbortDoc(hdc);
                docStarted = false;
                return new GdiPrintResult { Success = false, Error = "File PDF không có trang nào." };
            }

            int effDpi = Math.Max(150, Math.Min(renderDpi > 0 ? renderDpi : 300, Math.Min(Math.Max(dpiX, dpiY), 600)));
            bool sheetIsLandscape = horzRes > vertRes;
            int totalWork = totalPages * swLoops;
            int workIdx = 0;

            void RenderAndSendPage(int pageIdx)
            {
                var (pageWpt, pageHpt) = _pdfService.GetPageSizePoints(pdfPath, pageIdx);
                bool pageIsLandscape = pageWpt > pageHpt;
                bool rotate90 = orientationMode == "auto" && (pageIsLandscape != sheetIsLandscape);

                double contentWpt = rotate90 ? pageHpt : pageWpt;
                double contentHpt = rotate90 ? pageWpt : pageHpt;

                var (srcW, srcH, rawBgr) = _pdfService.RenderPageToBgr24(pdfPath, pageIdx, effDpi, rotate90);
                if (forceMonochromePixels)
                    ConvertBgr24ToGrayscaleInPlace(rawBgr, srcW, srcH);

                double naturalWpx = contentWpt / 72.0 * dpiX;
                double naturalHpx = contentHpt / 72.0 * dpiY;

                double dstWDouble, dstHDouble;
                if (scaleMode == "actual")
                {
                    dstWDouble = naturalWpx;
                    dstHDouble = naturalHpx;
                }
                else if (scaleMode == "custom")
                {
                    double factor = Math.Clamp(scalePercent, 10, 400) / 100.0;
                    dstWDouble = naturalWpx * factor;
                    dstHDouble = naturalHpx * factor;
                }
                else if (scaleMode == "shrink")
                {
                    double ratio = Math.Min(Math.Min(horzRes / naturalWpx, vertRes / naturalHpx), 1.0);
                    dstWDouble = naturalWpx * ratio;
                    dstHDouble = naturalHpx * ratio;
                }
                else
                {
                    double ratio = Math.Min(horzRes / naturalWpx, vertRes / naturalHpx);
                    dstWDouble = naturalWpx * ratio;
                    dstHDouble = naturalHpx * ratio;
                }

                int dstW = Math.Max(1, (int)Math.Round(dstWDouble));
                int dstH = Math.Max(1, (int)Math.Round(dstHDouble));
                int dstX, dstY;
                if (scaleMode is "actual" or "custom")
                {
                    // Align to physical sheet center so 100% actual pages keep exact original margins
                    dstX = (physW - dstW) / 2 - offX;
                    dstY = (physH - dstH) / 2 - offY;
                }
                else
                {
                    // Center strictly within the printable area so nothing is clipped
                    dstX = Math.Max(0, (horzRes - dstW) / 2);
                    dstY = Math.Max(0, (vertRes - dstH) / 2);
                }

                var bmi = new BITMAPINFO
                {
                    bmiHeader = new BITMAPINFOHEADER
                    {
                        biSize = (uint)Marshal.SizeOf<BITMAPINFOHEADER>(),
                        biWidth = srcW,
                        biHeight = -srcH, // top-down DIB
                        biPlanes = 1,
                        biBitCount = 24,
                        biCompression = BI_RGB,
                        biSizeImage = (uint)rawBgr.Length
                    }
                };

                if (StartPage(hdc) <= 0)
                    throw new InvalidOperationException($"StartPage thất bại tại trang {pageIdx + 1}");

                SetStretchBltMode(hdc, HALFTONE);
                int drawn = StretchDIBits(
                    hdc,
                    dstX, dstY, dstW, dstH,
                    0, 0, srcW, srcH,
                    rawBgr, ref bmi, DIB_RGB_COLORS, SRCCOPY);

                if (drawn == 0)
                {
                    EndPage(hdc);
                    throw new InvalidOperationException($"StretchDIBits thất bại tại trang {pageIdx + 1}");
                }

                if (EndPage(hdc) <= 0)
                    throw new InvalidOperationException($"EndPage thất bại tại trang {pageIdx + 1}");

                pagesSent++;
                workIdx++;
                onPageProgress?.Invoke(workIdx, totalWork);
            }

            if (swLoops > 1 && !collate)
            {
                // Uncollated software copies: [1,1,2,2]
                for (int pageIdx = 0; pageIdx < totalPages; pageIdx++)
                {
                    for (int loop = 0; loop < swLoops; loop++)
                    {
                        if (cancellationToken.IsCancellationRequested)
                        {
                            AbortDoc(hdc);
                            docStarted = false;
                            return new GdiPrintResult { Success = false, Cancelled = true, Error = "Đã hủy lệnh in." };
                        }
                        RenderAndSendPage(pageIdx);
                    }
                }
            }
            else
            {
                // Collated software copies (or single loop with hardware copies): [1,2,1,2]
                for (int loop = 0; loop < swLoops; loop++)
                {
                    for (int pageIdx = 0; pageIdx < totalPages; pageIdx++)
                    {
                        if (cancellationToken.IsCancellationRequested)
                        {
                            AbortDoc(hdc);
                            docStarted = false;
                            return new GdiPrintResult { Success = false, Cancelled = true, Error = "Đã hủy lệnh in." };
                        }
                        RenderAndSendPage(pageIdx);
                    }
                }
            }

            if (docStarted)
            {
                EndDoc(hdc);
                docStarted = false;
            }

            string appliedSummary = FormatDriverSummary(printerName, finalDm, caps);
            return new GdiPrintResult
            {
                Success = true,
                Engine = "gdi",
                PagesSent = pagesSent,
                CopiesHw = hwCopies,
                DriverExtraUsed = HasCustomDriverExtra(printerName, finalDm),
                Message = $"Đã gửi {pagesSent} trang x {hwCopies} bản ({appliedSummary}) tới '{printerName}'."
            };
        }
        catch (Exception ex)
        {
            if (docStarted)
            {
                try { AbortDoc(hdc); } catch { }
            }
            return new GdiPrintResult
            {
                Success = false,
                Engine = "gdi",
                Error = $"Lỗi Windows GDI khi in tới '{printerName}': {ex.Message}"
            };
        }
        finally
        {
            DeleteDC(hdc);
        }
    }

    // ==================== PRINTTICKET HELPERS (STAPLE & V4 DRIVERS) ====================

    private static bool IsV4DevMode(byte[]? dmBytes)
    {
        if (dmBytes == null || dmBytes.Length < 224) return false;
        var dm = BytesToStruct<DEVMODEW>(dmBytes);
        if (dm.dmSize <= 0 || dm.dmSize >= dmBytes.Length) return false;
        // Windows V4 XPS/IPP drivers store "V4DM" signature inside dmDriverExtra
        var extra = dmBytes.AsSpan(dm.dmSize);
        ReadOnlySpan<byte> sig = "V4DM"u8;
        return extra.IndexOf(sig) >= 0;
    }

    public static bool CheckPrintTicketStapleSupported(string printerName)
    {
        if (string.IsNullOrWhiteSpace(printerName)) return false;
        try
        {
            using var server = new LocalPrintServer();
            using var queue = server.GetPrintQueue(printerName);
            using var capsStream = queue.GetPrintCapabilitiesAsXml();
            var doc = new XmlDocument();
            doc.Load(capsStream);
            var ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("psf", "http://schemas.microsoft.com/windows/2003/08/printing/printschemaframework");
            ns.AddNamespace("psk", "http://schemas.microsoft.com/windows/2003/08/printing/printschemakeywords");
            var options = doc.SelectNodes("//psf:Feature[@name='psk:JobStapleAllDocuments']/psf:Option", ns);
            return options != null && options.Count > 1;
        }
        catch
        {
            return false;
        }
    }

    public static int ReadStapleFromDevMode(string printerName, byte[]? dmBytes)
    {
        if (string.IsNullOrWhiteSpace(printerName) || dmBytes == null || dmBytes.Length < Marshal.SizeOf<DEVMODEW>())
            return 0;

        try
        {
            using var server = new LocalPrintServer();
            using var queue = server.GetPrintQueue(printerName);
            using var conv = new PrintTicketConverter(printerName, queue.ClientPrintSchemaVersion);
            var pt = conv.ConvertDevModeToPrintTicket(dmBytes);
            return pt.Stapling switch
            {
                Stapling.StapleTopLeft or Stapling.StapleTopRight or Stapling.StapleBottomLeft or Stapling.StapleBottomRight => 1,
                Stapling.StapleDualLeft or Stapling.StapleDualRight or Stapling.StapleDualTop or Stapling.StapleDualBottom => 2,
                Stapling.SaddleStitch => 3,
                _ => 0
            };
        }
        catch
        {
            return 0;
        }
    }

    private static byte[] ApplyPrintTicketOverrides(
        string printerName,
        byte[] dmBytes,
        DevModeOverrides overrides,
        bool syncAllV4Fields)
    {
        try
        {
            using var server = new LocalPrintServer();
            using var queue = server.GetPrintQueue(printerName);
            using var conv = new PrintTicketConverter(printerName, queue.ClientPrintSchemaVersion);
            var pt = conv.ConvertDevModeToPrintTicket(dmBytes);
            bool modified = false;

            if (overrides.Staple.HasValue)
            {
                var currentStaple = pt.Stapling ?? Stapling.None;
                Stapling targetStaple = overrides.Staple.Value switch
                {
                    1 => Stapling.StapleTopLeft,
                    2 => Stapling.StapleDualLeft,
                    3 => Stapling.SaddleStitch,
                    _ => Stapling.None
                };

                if (targetStaple != currentStaple)
                {
                    pt.Stapling = targetStaple;
                    modified = true;
                }
            }

            if (syncAllV4Fields)
            {
                if (overrides.Color.HasValue)
                {
                    pt.OutputColor = overrides.Color.Value == 1 ? OutputColor.Color : OutputColor.Monochrome;
                    modified = true;
                }
                if (overrides.Duplex.HasValue)
                {
                    pt.Duplexing = overrides.Duplex.Value switch
                    {
                        1 => Duplexing.TwoSidedLongEdge,
                        2 => Duplexing.TwoSidedShortEdge,
                        _ => Duplexing.OneSided
                    };
                    modified = true;
                }
                if (overrides.Orientation is "portrait" or "landscape")
                {
                    pt.PageOrientation = overrides.Orientation == "landscape" ? PageOrientation.Landscape : PageOrientation.Portrait;
                    modified = true;
                }
                if (overrides.Copies is > 0)
                {
                    pt.CopyCount = Math.Max(1, overrides.Copies.Value);
                    modified = true;
                }
                if (overrides.Collate.HasValue)
                {
                    pt.Collation = overrides.Collate.Value ? Collation.Collated : Collation.Uncollated;
                    modified = true;
                }
                if (overrides.PaperCode is > 0)
                {
                    PageMediaSizeName? pmsName = overrides.PaperCode.Value switch
                    {
                        8 => PageMediaSizeName.ISOA3,
                        9 => PageMediaSizeName.ISOA4,
                        11 => PageMediaSizeName.ISOA5,
                        1 => PageMediaSizeName.NorthAmericaLetter,
                        5 => PageMediaSizeName.NorthAmericaLegal,
                        12 => PageMediaSizeName.JISB4,
                        13 => PageMediaSizeName.JISB5,
                        _ => null
                    };
                    if (pmsName.HasValue)
                    {
                        pt.PageMediaSize = new PageMediaSize(pmsName.Value);
                        modified = true;
                    }
                }
            }

            if (!modified)
                return dmBytes;

            var validated = queue.MergeAndValidatePrintTicket(pt, pt).ValidatedPrintTicket;
            byte[] converted = conv.ConvertPrintTicketToDevMode(validated, BaseDevModeType.PrinterDefault);
            return converted is { Length: > 0 } && converted.Length >= Marshal.SizeOf<DEVMODEW>()
                ? converted
                : dmBytes;
        }
        catch
        {
            return dmBytes;
        }
    }

    // ==================== NATIVE HELPERS ====================

    public static void ConvertBgr24ToGrayscaleInPlace(byte[] bgr24, int width, int height)
    {
        if (bgr24 == null || width <= 0 || height <= 0) return;
        int stride = ((width * 3 + 3) / 4) * 4;
        if (bgr24.Length < stride * height) return;

        for (int y = 0; y < height; y++)
        {
            int rowStart = y * stride;
            for (int x = 0; x < width; x++)
            {
                int i = rowStart + x * 3;
                byte gray = (byte)((29 * bgr24[i] + 150 * bgr24[i + 1] + 77 * bgr24[i + 2]) >> 8);
                bgr24[i] = gray;
                bgr24[i + 1] = gray;
                bgr24[i + 2] = gray;
            }
        }
    }

    private nint MakeNativeDevNames(string device, string driver = "winspool", string output = "")
    {
        int hdrSize = Marshal.SizeOf<DEVNAMES>();
        ushort wHdr = (ushort)(hdrSize / 2);
        ushort wDrv = wHdr;
        ushort wDev = (ushort)(wDrv + driver.Length + 1);
        ushort wOut = (ushort)(wDev + device.Length + 1);
        int totalChars = wOut + output.Length + 1;

        nint hMem = GlobalAlloc(0x0002, (nuint)(totalChars * 2));
        if (hMem == nint.Zero) return nint.Zero;

        nint p = GlobalLock(hMem);
        if (p == nint.Zero)
        {
            GlobalFree(hMem);
            return nint.Zero;
        }

        try
        {
            var dn = new DEVNAMES { wDriverOffset = wDrv, wDeviceOffset = wDev, wOutputOffset = wOut, wDefault = 0 };
            Marshal.StructureToPtr(dn, p, false);
            CopyUnicodeString(p + wDrv * 2, driver);
            CopyUnicodeString(p + wDev * 2, device);
            CopyUnicodeString(p + wOut * 2, output);
            return hMem;
        }
        finally
        {
            GlobalUnlock(hMem);
        }
    }

    private nint MakeNativeDevModeFull(string printerName, int copies, int duplex, int color, string paper, byte[]? baseDmBytes)
    {
        var caps = GetPrinterCapabilities(printerName);
        int paperCode = caps.Papers.FirstOrDefault(p => p.Canonical.Equals(TextHelper.NormalizePaperName(paper), StringComparison.OrdinalIgnoreCase))?.Code
            ?? TextHelper.NormalizePaperName(paper).ToUpperInvariant() switch
            {
                "A3" => 8, "A4" => 9, "A5" => 11, "LETTER" => 1, "LEGAL" => 5, _ => 9
            };

        byte[]? dmBytes = UpdateDevModeBytes(printerName, baseDmBytes, new DevModeOverrides
        {
            Copies = Math.Max(1, copies),
            Duplex = duplex,
            Color = color,
            PaperCode = paperCode
        });

        if (dmBytes == null)
            return nint.Zero;

        nint hMem = GlobalAlloc(0x0002, (nuint)dmBytes.Length);
        if (hMem == nint.Zero) return nint.Zero;

        nint p = GlobalLock(hMem);
        if (p == nint.Zero)
        {
            GlobalFree(hMem);
            return nint.Zero;
        }

        try
        {
            Marshal.Copy(dmBytes, 0, p, dmBytes.Length);
            return hMem;
        }
        finally
        {
            GlobalUnlock(hMem);
        }
    }

    private static void CopyUnicodeString(nint dest, string value)
    {
        char[] chars = (value + "\0").ToCharArray();
        Marshal.Copy(chars, 0, dest, chars.Length);
    }

    private static uint QueryDword(string printerName, string portName, ushort cap, uint defaultVal = 0)
    {
        try
        {
            uint val = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, nint.Zero, nint.Zero);
            return val == 0xFFFFFFFF ? defaultVal : val;
        }
        catch { return defaultVal; }
    }

    private static short[] QueryWordArray(string printerName, string portName, ushort cap)
    {
        try
        {
            uint cnt = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, nint.Zero, nint.Zero);
            if (cnt == 0xFFFFFFFF || cnt == 0 || cnt > 4096) return [];
            nint buf = Marshal.AllocHGlobal((int)cnt * 2);
            try
            {
                uint got = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, buf, nint.Zero);
                if (got == 0xFFFFFFFF) return [];
                int len = (int)Math.Min(cnt, got);
                short[] arr = new short[len];
                Marshal.Copy(buf, arr, 0, len);
                return arr;
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        catch { return []; }
    }

    private static uint[] QueryDwordArray(string printerName, string portName, ushort cap)
    {
        try
        {
            uint cnt = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, nint.Zero, nint.Zero);
            if (cnt == 0xFFFFFFFF || cnt == 0 || cnt > 4096) return [];
            nint buf = Marshal.AllocHGlobal((int)cnt * 4);
            try
            {
                uint got = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, buf, nint.Zero);
                if (got == 0xFFFFFFFF) return [];
                int len = (int)Math.Min(cnt, got);
                int[] tmp = new int[len];
                Marshal.Copy(buf, tmp, 0, len);
                return tmp.Select(v => unchecked((uint)v)).ToArray();
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        catch { return []; }
    }

    private static string[] QueryStringArray(string printerName, string portName, ushort cap, int charsPerItem)
    {
        try
        {
            uint cnt = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, nint.Zero, nint.Zero);
            if (cnt == 0xFFFFFFFF || cnt == 0 || cnt > 4096) return [];
            int bytesPerItem = charsPerItem * 2;
            nint buf = Marshal.AllocHGlobal((int)cnt * bytesPerItem);
            try
            {
                uint got = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, buf, nint.Zero);
                if (got == 0xFFFFFFFF) return [];
                int len = (int)Math.Min(cnt, got);
                string[] outArr = new string[len];
                for (int i = 0; i < len; i++)
                {
                    string s = Marshal.PtrToStringUni(buf + i * bytesPerItem, charsPerItem) ?? "";
                    int nul = s.IndexOf('\0');
                    outArr[i] = (nul >= 0 ? s[..nul] : s).Trim();
                }
                return outArr;
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        catch { return []; }
    }

    private static (double W, double H)[] QueryPoints(string printerName, string portName, ushort cap)
    {
        try
        {
            uint cnt = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, nint.Zero, nint.Zero);
            if (cnt == 0xFFFFFFFF || cnt == 0 || cnt > 4096) return [];
            nint buf = Marshal.AllocHGlobal((int)cnt * 8);
            try
            {
                uint got = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, cap, buf, nint.Zero);
                if (got == 0xFFFFFFFF) return [];
                int len = (int)Math.Min(cnt, got);
                int[] raw = new int[len * 2];
                Marshal.Copy(buf, raw, 0, raw.Length);
                var result = new (double, double)[len];
                for (int i = 0; i < len; i++)
                    result[i] = (Math.Round(raw[i * 2] / 10.0, 1), Math.Round(raw[i * 2 + 1] / 10.0, 1));
                return result;
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        catch { return []; }
    }

    private static List<DriverResolutionInfo> QueryResolutions(string printerName, string portName)
    {
        var outList = new List<DriverResolutionInfo>();
        try
        {
            uint cnt = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, DC_ENUMRESOLUTIONS, nint.Zero, nint.Zero);
            if (cnt == 0xFFFFFFFF || cnt == 0 || cnt > 256) return outList;
            nint buf = Marshal.AllocHGlobal((int)cnt * 8);
            try
            {
                uint got = DeviceCapabilities(printerName, string.IsNullOrEmpty(portName) ? null : portName, DC_ENUMRESOLUTIONS, buf, nint.Zero);
                if (got == 0xFFFFFFFF) return outList;
                int len = (int)Math.Min(cnt, got);
                int[] raw = new int[len * 2];
                Marshal.Copy(buf, raw, 0, raw.Length);
                var seen = new HashSet<(int, int)>();
                for (int i = 0; i < len; i++)
                {
                    int x = raw[i * 2];
                    int y = raw[i * 2 + 1];
                    if (x > 0 && seen.Add((x, y)))
                    {
                        outList.Add(new DriverResolutionInfo
                        {
                            XDpi = x,
                            YDpi = y,
                            Label = x != y ? $"{x} x {y} dpi" : $"{x} dpi"
                        });
                    }
                }
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        catch { }
        return outList;
    }

    private static T BytesToStruct<T>(byte[] bytes) where T : struct
    {
        int size = Marshal.SizeOf<T>();
        nint ptr = Marshal.AllocHGlobal(size);
        try
        {
            Marshal.Copy(bytes, 0, ptr, Math.Min(bytes.Length, size));
            return Marshal.PtrToStructure<T>(ptr);
        }
        finally
        {
            Marshal.FreeHGlobal(ptr);
        }
    }

    private static void WriteStructToBytes<T>(T value, byte[] dest) where T : struct
    {
        int size = Marshal.SizeOf<T>();
        nint ptr = Marshal.AllocHGlobal(size);
        try
        {
            Marshal.StructureToPtr(value, ptr, false);
            Marshal.Copy(ptr, dest, 0, Math.Min(dest.Length, size));
        }
        finally
        {
            Marshal.FreeHGlobal(ptr);
        }
    }

    // ==================== P/INVOKE SIGNATURES & STRUCTS ====================

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct DEVMODEW
    {
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
        public string dmDeviceName;
        public ushort dmSpecVersion;
        public ushort dmDriverVersion;
        public ushort dmSize;
        public ushort dmDriverExtra;
        public uint dmFields;
        public short dmOrientation;
        public short dmPaperSize;
        public short dmPaperLength;
        public short dmPaperWidth;
        public short dmScale;
        public short dmCopies;
        public short dmDefaultSource;
        public short dmPrintQuality;
        public short dmColor;
        public short dmDuplex;
        public short dmYResolution;
        public short dmTTOption;
        public short dmCollate;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
        public string dmFormName;
        public ushort dmLogPixels;
        public uint dmBitsPerPel;
        public uint dmPelsWidth;
        public uint dmPelsHeight;
        public uint dmDisplayFlags;
        public uint dmDisplayFrequency;
        public uint dmICMMethod;
        public uint dmICMIntent;
        public uint dmMediaType;
        public uint dmDitherType;
        public uint dmReserved1;
        public uint dmReserved2;
        public uint dmPanningWidth;
        public uint dmPanningHeight;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct PRINTER_INFO_2
    {
        public string? pServerName;
        public string? pPrinterName;
        public string? pShareName;
        public string? pPortName;
        public string? pDriverName;
        public string? pComment;
        public string? pLocation;
        public nint pDevMode;
        public string? pSepFile;
        public string? pPrintProcessor;
        public string? pDatatype;
        public string? pParameters;
        public nint pSecurityDescriptor;
        public uint Attributes;
        public uint Priority;
        public uint DefaultPriority;
        public uint StartTime;
        public uint UntilTime;
        public uint Status;
        public uint cJobs;
        public uint AveragePPM;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct DOCINFOW
    {
        public int cbSize;
        public string? lpszDocName;
        public string? lpszOutput;
        public string? lpszDatatype;
        public uint fwType;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BITMAPINFOHEADER
    {
        public uint biSize;
        public int biWidth;
        public int biHeight;
        public ushort biPlanes;
        public ushort biBitCount;
        public uint biCompression;
        public uint biSizeImage;
        public int biXPelsPerMeter;
        public int biYPelsPerMeter;
        public uint biClrUsed;
        public uint biClrImportant;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BITMAPINFO
    {
        public BITMAPINFOHEADER bmiHeader;
        public uint bmiColor0;
        public uint bmiColor1;
        public uint bmiColor2;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct PRINTDLGW
    {
        public uint lStructSize;
        public nint hwndOwner;
        public nint hDevMode;
        public nint hDevNames;
        public nint hDC;
        public uint Flags;
        public ushort nFromPage;
        public ushort nToPage;
        public ushort nMinPage;
        public ushort nMaxPage;
        public ushort nCopies;
        public nint hInstance;
        public nint lCustData;
        public nint lpfnPrintHook;
        public nint lpfnSetupHook;
        public string? lpPrintTemplateName;
        public string? lpSetupTemplateName;
        public nint hPrintTemplate;
        public nint hSetupTemplate;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct DEVNAMES
    {
        public ushort wDriverOffset;
        public ushort wDeviceOffset;
        public ushort wOutputOffset;
        public ushort wDefault;
    }

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool GetDefaultPrinter(StringBuilder pszBuffer, ref int pcchBuffer);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool OpenPrinter(string pPrinterName, out nint phPrinter, nint pDefault);

    [DllImport("winspool.drv", SetLastError = true)]
    private static extern bool ClosePrinter(nint hPrinter);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool GetPrinter(nint hPrinter, uint level, nint pPrinter, int cbBuf, out int pcbNeeded);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int DocumentProperties(nint hwnd, nint hPrinter, string pDeviceName, nint pDevModeOutput, nint pDevModeInput, int fMode);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint DeviceCapabilities(string pDevice, string? pPort, ushort fwCapability, nint pOutput, nint pDevMode);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern nint CreateDC(string lpszDriver, string lpszDevice, string? lpszOutput, nint lpInitData);

    [DllImport("gdi32.dll", SetLastError = true)]
    private static extern bool DeleteDC(nint hdc);

    [DllImport("gdi32.dll")]
    private static extern int GetDeviceCaps(nint hdc, int nIndex);

    [DllImport("gdi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int StartDoc(nint hdc, ref DOCINFOW lpdi);

    [DllImport("gdi32.dll")]
    private static extern int EndDoc(nint hdc);

    [DllImport("gdi32.dll")]
    private static extern int AbortDoc(nint hdc);

    [DllImport("gdi32.dll")]
    private static extern int StartPage(nint hdc);

    [DllImport("gdi32.dll")]
    private static extern int EndPage(nint hdc);

    [DllImport("gdi32.dll")]
    private static extern int SetStretchBltMode(nint hdc, int mode);

    [DllImport("gdi32.dll")]
    private static extern int StretchDIBits(
        nint hdc, int xDest, int yDest, int destWidth, int destHeight,
        int xSrc, int ySrc, int srcWidth, int srcHeight,
        byte[] lpBits, ref BITMAPINFO lpBitsInfo, uint iUsage, uint rop);

    [DllImport("comdlg32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool PrintDlg(ref PRINTDLGW lppd);

    [DllImport("kernel32.dll")]
    private static extern nint GlobalAlloc(uint uFlags, nuint dwBytes);

    [DllImport("kernel32.dll")]
    private static extern nint GlobalLock(nint hMem);

    [DllImport("kernel32.dll")]
    private static extern bool GlobalUnlock(nint hMem);

    [DllImport("kernel32.dll")]
    private static extern nuint GlobalSize(nint hMem);

    [DllImport("kernel32.dll")]
    private static extern nint GlobalFree(nint hMem);
}

using System.Collections.Concurrent;
using System.Runtime.InteropServices;

namespace QuanLyInAn.Core.Services;

public sealed class OfficeComPool : IDisposable
{
    private readonly BlockingCollection<(Action Action, TaskCompletionSource<bool> Tcs)> _queue = new();
    private readonly Thread _staThread;
    private bool _disposed;

    private object? _wordApp;
    private object? _excelApp;
    private object? _pptApp;

    public OfficeComPool()
    {
        _staThread = new Thread(RunStaLoop)
        {
            IsBackground = true,
            Name = "OfficeComStaPool"
        };
        _staThread.SetApartmentState(ApartmentState.STA);
        _staThread.Start();
    }

    private void RunStaLoop()
    {
        foreach (var (action, tcs) in _queue.GetConsumingEnumerable())
        {
            try
            {
                action();
                tcs.TrySetResult(true);
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }
        }

        ShutdownApps();
    }

    private T ExecuteOnSta<T>(Func<T> func)
    {
        if (_disposed)
            throw new ObjectDisposedException(nameof(OfficeComPool));

        T result = default!;
        var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        _queue.Add((() => result = func(), tcs));
        tcs.Task.GetAwaiter().GetResult();
        return result;
    }

    // ==================== WORD ====================

    private dynamic? GetOrCreateWord(out string error)
    {
        error = string.Empty;
        if (_wordApp != null)
        {
            try
            {
                _ = ((dynamic)_wordApp).Version;
                return _wordApp;
            }
            catch
            {
                ReleaseCom(_wordApp);
                _wordApp = null;
            }
        }

        var type = Type.GetTypeFromProgID("Word.Application");
        if (type == null)
        {
            error = "Máy chưa cài Microsoft Word.";
            return null;
        }

        _wordApp = Activator.CreateInstance(type);
        if (_wordApp == null)
        {
            error = "Không khởi tạo được Microsoft Word.";
            return null;
        }

        dynamic w = _wordApp;
        w.Visible = false;
        w.DisplayAlerts = 0;
        try { w.AutomationSecurity = 3; } catch { }
        return w;
    }

    public (bool Success, string Error) ExportWordToPdf(string inputPath, string outputPdfPath)
    {
        return ExecuteOnSta(() =>
        {
            string err = string.Empty;
            dynamic? word = GetOrCreateWord(out err);
            if (word == null) return (false, err);

            object? docs = null;
            object? doc = null;
            try
            {
                docs = word.Documents;
                doc = ((dynamic)docs).Open(
                    Path.GetFullPath(inputPath),
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    PasswordDocument: "",
                    Visible: false);
                ((dynamic)doc).ExportAsFixedFormat(
                    OutputFileName: Path.GetFullPath(outputPdfPath),
                    ExportFormat: 17,
                    OpenAfterExport: false,
                    OptimizeFor: 0);
                ((dynamic)doc).Close(SaveChanges: false);
                return (File.Exists(outputPdfPath), string.Empty);
            }
            catch (Exception ex)
            {
                return (false, $"Lỗi chuyển Word sang PDF: {ex.Message}");
            }
            finally
            {
                ReleaseCom(doc);
                ReleaseCom(docs);
            }
        });
    }

    public (bool Success, int ExactPages, string Error) PrintWordDirect(
        string inputPath,
        string printerName,
        int copies = 1,
        string? pageRange = null)
    {
        return ExecuteOnSta(() =>
        {
            string err = string.Empty;
            dynamic? word = GetOrCreateWord(out err);
            if (word == null) return (false, 0, err);

            object? docs = null;
            object? doc = null;
            string? prevPrinter = null;
            try
            {
                try { prevPrinter = (string)word.ActivePrinter; } catch { }
                if (!string.IsNullOrWhiteSpace(printerName))
                    word.ActivePrinter = printerName;

                docs = word.Documents;
                doc = ((dynamic)docs).Open(
                    Path.GetFullPath(inputPath),
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    PasswordDocument: "",
                    Visible: false);

                int exactPages = 1;
                try { exactPages = Math.Max(1, (int)((dynamic)doc).ComputeStatistics(2)); } catch { }

                if (!string.IsNullOrWhiteSpace(pageRange))
                {
                    // wdPrintRangeOfPages = 4
                    ((dynamic)doc).PrintOut(
                        Background: false,
                        Range: 4,
                        Copies: Math.Max(1, copies),
                        Pages: pageRange.Trim(),
                        Collate: true);
                }
                else
                {
                    // wdPrintAllDocument = 0
                    ((dynamic)doc).PrintOut(
                        Background: false,
                        Range: 0,
                        Copies: Math.Max(1, copies),
                        Collate: true);
                }

                ((dynamic)doc).Close(SaveChanges: false);
                return (true, exactPages, $"Đã in trực tiếp từ Word tới [{printerName}].");
            }
            catch (Exception ex)
            {
                return (false, 0, $"Lỗi in trực tiếp Word: {ex.Message}");
            }
            finally
            {
                ReleaseCom(doc);
                ReleaseCom(docs);
                if (!string.IsNullOrWhiteSpace(prevPrinter))
                {
                    try { word.ActivePrinter = prevPrinter; } catch { }
                }
            }
        });
    }

    // ==================== EXCEL ====================

    private dynamic? GetOrCreateExcel(out string error)
    {
        error = string.Empty;
        if (_excelApp != null)
        {
            try
            {
                _ = ((dynamic)_excelApp).Version;
                return _excelApp;
            }
            catch
            {
                ReleaseCom(_excelApp);
                _excelApp = null;
            }
        }

        var type = Type.GetTypeFromProgID("Excel.Application");
        if (type == null)
        {
            error = "Máy chưa cài Microsoft Excel.";
            return null;
        }

        _excelApp = Activator.CreateInstance(type);
        if (_excelApp == null)
        {
            error = "Không khởi tạo được Microsoft Excel.";
            return null;
        }

        dynamic ex = _excelApp;
        ex.Visible = false;
        ex.DisplayAlerts = false;
        try { ex.AutomationSecurity = 3; } catch { }
        return ex;
    }

    public (bool Success, string Error) ExportExcelToPdf(string inputPath, string outputPdfPath)
    {
        return ExecuteOnSta(() =>
        {
            string err = string.Empty;
            dynamic? excel = GetOrCreateExcel(out err);
            if (excel == null) return (false, err);

            object? workbooks = null;
            object? wb = null;
            try
            {
                workbooks = excel.Workbooks;
                wb = ((dynamic)workbooks).Open(
                    Path.GetFullPath(inputPath),
                    UpdateLinks: 0,
                    ReadOnly: true,
                    IgnoreReadOnlyRecommended: true);
                ((dynamic)wb).ExportAsFixedFormat(0, Path.GetFullPath(outputPdfPath));
                ((dynamic)wb).Close(SaveChanges: false);
                return (File.Exists(outputPdfPath), string.Empty);
            }
            catch (Exception ex)
            {
                return (false, $"Lỗi chuyển Excel sang PDF: {ex.Message}");
            }
            finally
            {
                ReleaseCom(wb);
                ReleaseCom(workbooks);
            }
        });
    }

    public (bool Success, int ExactPages, string Error) PrintExcelDirect(
        string inputPath,
        string printerName,
        int copies = 1)
    {
        return ExecuteOnSta(() =>
        {
            string err = string.Empty;
            dynamic? excel = GetOrCreateExcel(out err);
            if (excel == null) return (false, 0, err);

            object? workbooks = null;
            object? wb = null;
            try
            {
                workbooks = excel.Workbooks;
                wb = ((dynamic)workbooks).Open(
                    Path.GetFullPath(inputPath),
                    UpdateLinks: 0,
                    ReadOnly: true,
                    IgnoreReadOnlyRecommended: true);
                ((dynamic)wb).PrintOutEx(
                    Copies: Math.Max(1, copies),
                    Preview: false,
                    ActivePrinter: printerName,
                    Collate: true);
                ((dynamic)wb).Close(SaveChanges: false);
                return (true, 1, $"Đã in trực tiếp từ Excel tới [{printerName}].");
            }
            catch (Exception ex)
            {
                return (false, 0, $"Lỗi in trực tiếp Excel: {ex.Message}");
            }
            finally
            {
                ReleaseCom(wb);
                ReleaseCom(workbooks);
            }
        });
    }

    // ==================== POWERPOINT ====================

    private dynamic? GetOrCreatePowerPoint(out string error)
    {
        error = string.Empty;
        if (_pptApp != null)
        {
            try
            {
                _ = ((dynamic)_pptApp).Version;
                return _pptApp;
            }
            catch
            {
                ReleaseCom(_pptApp);
                _pptApp = null;
            }
        }

        var type = Type.GetTypeFromProgID("PowerPoint.Application");
        if (type == null)
        {
            error = "Máy chưa cài Microsoft PowerPoint.";
            return null;
        }

        _pptApp = Activator.CreateInstance(type);
        if (_pptApp == null)
        {
            error = "Không khởi tạo được Microsoft PowerPoint.";
            return null;
        }

        return _pptApp;
    }

    public (bool Success, string Error) ExportPowerPointToPdf(string inputPath, string outputPdfPath)
    {
        return ExecuteOnSta(() =>
        {
            string err = string.Empty;
            dynamic? ppt = GetOrCreatePowerPoint(out err);
            if (ppt == null) return (false, err);

            object? presentations = null;
            object? pres = null;
            try
            {
                presentations = ppt.Presentations;
                pres = ((dynamic)presentations).Open(
                    Path.GetFullPath(inputPath),
                    ReadOnly: -1,
                    Untitled: 0,
                    WithWindow: 0);
                ((dynamic)pres).SaveAs(Path.GetFullPath(outputPdfPath), 32); // ppSaveAsPDF = 32
                ((dynamic)pres).Close();
                return (File.Exists(outputPdfPath), string.Empty);
            }
            catch (Exception ex)
            {
                return (false, $"Lỗi chuyển PowerPoint sang PDF: {ex.Message}");
            }
            finally
            {
                ReleaseCom(pres);
                ReleaseCom(presentations);
            }
        });
    }

    public (bool Success, int ExactPages, string Error) PrintPowerPointDirect(
        string inputPath,
        string printerName,
        int copies = 1)
    {
        return ExecuteOnSta(() =>
        {
            string err = string.Empty;
            dynamic? ppt = GetOrCreatePowerPoint(out err);
            if (ppt == null) return (false, 0, err);

            object? presentations = null;
            object? pres = null;
            object? printOpts = null;
            try
            {
                presentations = ppt.Presentations;
                pres = ((dynamic)presentations).Open(
                    Path.GetFullPath(inputPath),
                    ReadOnly: -1,
                    Untitled: 0,
                    WithWindow: 0);

                int slideCount = 1;
                try { slideCount = Math.Max(1, (int)((dynamic)pres).Slides.Count); } catch { }

                printOpts = ((dynamic)pres).PrintOptions;
                dynamic dOpts = printOpts;
                if (!string.IsNullOrWhiteSpace(printerName))
                    dOpts.ActivePrinter = printerName;
                dOpts.NumberOfCopies = Math.Max(1, copies);
                dOpts.Collate = -1; // msoTrue

                ((dynamic)pres).PrintOut();
                ((dynamic)pres).Close();
                return (true, slideCount, $"Đã in trực tiếp từ PowerPoint tới [{printerName}].");
            }
            catch (Exception ex)
            {
                return (false, 0, $"Lỗi in trực tiếp PowerPoint: {ex.Message}");
            }
            finally
            {
                ReleaseCom(printOpts);
                ReleaseCom(pres);
                ReleaseCom(presentations);
            }
        });
    }

    private void ShutdownApps()
    {
        if (_wordApp != null)
        {
            try { ((dynamic)_wordApp).Quit(SaveChanges: false); } catch { }
            ReleaseCom(_wordApp);
            _wordApp = null;
        }
        if (_excelApp != null)
        {
            try { ((dynamic)_excelApp).Quit(); } catch { }
            ReleaseCom(_excelApp);
            _excelApp = null;
        }
        if (_pptApp != null)
        {
            try { ((dynamic)_pptApp).Quit(); } catch { }
            ReleaseCom(_pptApp);
            _pptApp = null;
        }
    }

    private static void ReleaseCom(object? obj)
    {
        if (obj != null && Marshal.IsComObject(obj))
        {
            try { Marshal.ReleaseComObject(obj); } catch { }
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _queue.CompleteAdding();
        _staThread.Join(3000);
        _queue.Dispose();
    }
}

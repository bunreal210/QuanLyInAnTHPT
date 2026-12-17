using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Wpf.Windows;

public partial class FullscreenPreviewWindow : Window
{
    private readonly PdfProcessingService _pdfService;
    private readonly string _pdfPath;
    private readonly int _totalPages;
    private int _currentPage;
    private double _zoom = 1.0;

    public FullscreenPreviewWindow(PdfProcessingService pdfService, string pdfPath, int initialPage = 1)
    {
        InitializeComponent();
        _pdfService = pdfService;
        _pdfPath = pdfPath;
        _totalPages = Math.Max(1, _pdfService.GetPageCount(pdfPath));
        _currentPage = Math.Clamp(initialPage, 1, _totalPages);
        TxtTitle.Text = $"👁️ {Path.GetFileName(pdfPath)}";
        RenderCurrentPage();
    }

    private void RenderCurrentPage()
    {
        try
        {
            int dpi = (int)Math.Clamp(140 * _zoom, 72, 350);
            byte[] png = _pdfService.RenderPageToPngBytes(_pdfPath, _currentPage - 1, dpi);
            using var ms = new MemoryStream(png);
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.StreamSource = ms;
            bmp.EndInit();
            bmp.Freeze();
            ImgPreview.Source = bmp;
            TxtPageInfo.Text = $"Trang {_currentPage} / {_totalPages}";
            TxtZoom.Text = $"{(int)(_zoom * 100)}%";
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Không thể hiển thị trang: {ex.Message}", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    private void BtnPrev_Click(object sender, RoutedEventArgs e)
    {
        if (_currentPage > 1) { _currentPage--; RenderCurrentPage(); }
    }

    private void BtnNext_Click(object sender, RoutedEventArgs e)
    {
        if (_currentPage < _totalPages) { _currentPage++; RenderCurrentPage(); }
    }

    private void BtnZoomIn_Click(object sender, RoutedEventArgs e)
    {
        _zoom = Math.Min(2.5, _zoom + 0.25);
        RenderCurrentPage();
    }

    private void BtnZoomOut_Click(object sender, RoutedEventArgs e)
    {
        _zoom = Math.Max(0.5, _zoom - 0.25);
        RenderCurrentPage();
    }

    private void BtnClose_Click(object sender, RoutedEventArgs e) => Close();

    private void Window_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape) Close();
        else if (e.Key == Key.Left) BtnPrev_Click(sender, e);
        else if (e.Key == Key.Right) BtnNext_Click(sender, e);
    }
}

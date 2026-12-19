using Dapper;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Services;

public sealed class ReportService
{
    private readonly DatabaseService _db;

    public ReportService(DatabaseService db)
    {
        _db = db;
    }

    public DashboardSummary GetDashboardSummary()
    {
        using var conn = _db.CreateConnection();
        var today = conn.QueryFirst<(int Count, int Sheets, int SheetsA3, int SheetsA4Reg, int SheetsA4Cov, double Amount)>("""
            SELECT COUNT(*),
                   COALESCE(SUM(sheets), 0),
                   COALESCE(SUM(sheets_a3), 0),
                   COALESCE(SUM(sheets_a4_regular), 0),
                   COALESCE(SUM(sheets_a4_cover), 0),
                   COALESCE(SUM(amount), 0)
            FROM print_jobs
            WHERE date(created_at) = date('now', 'localtime')
              AND status NOT IN ('cancelled', 'error');
            """);

        var unpaid = conn.QueryFirst<(double Amount, int Count)>("""
            SELECT COALESCE(SUM(amount), 0), COUNT(*)
            FROM print_jobs
            WHERE paid_status = 'unpaid' AND is_free = 0
              AND status NOT IN ('cancelled', 'error');
            """);

        double paidAmount = conn.ExecuteScalar<double>("""
            SELECT COALESCE(SUM(amount), 0)
            FROM print_jobs
            WHERE paid_status = 'paid'
              AND status NOT IN ('cancelled', 'error');
            """);

        return new DashboardSummary
        {
            TodayJobs = today.Count,
            TodaySheets = today.Sheets,
            TodaySheetsA3 = today.SheetsA3,
            TodaySheetsA4Regular = today.SheetsA4Reg,
            TodaySheetsA4Cover = today.SheetsA4Cov,
            TodayAmount = today.Amount,
            UnpaidAmount = unpaid.Amount,
            UnpaidJobs = unpaid.Count,
            PaidAmount = paidAmount
        };
    }

    public List<RequesterReportRow> GetReportByRequesters(string timeRange = "month")
    {
        string whereTime = timeRange switch
        {
            "today" => " AND date(j.created_at) = date('now', 'localtime')",
            "week" => " AND j.created_at >= date('now', '-7 days', 'localtime')",
            "month" => " AND j.created_at >= date('now', 'start of month', 'localtime')",
            _ => ""
        };

        using var conn = _db.CreateConnection();
        string sql = $"""
            SELECT r.id, r.name, r.type, r.department, r.grade,
                   COUNT(j.id) AS JobCount,
                   COALESCE(SUM(j.sheets_a3), 0) AS TotalSheetsA3,
                   COALESCE(SUM(j.sheets_a4_regular), 0) AS TotalSheetsA4Regular,
                   COALESCE(SUM(j.sheets_a4_cover), 0) AS TotalSheetsA4Cover,
                   COALESCE(SUM(j.sheets), 0) AS TotalSheets,
                   COALESCE(SUM(j.amount), 0) AS TotalAmount,
                   COALESCE(SUM(CASE WHEN j.paid_status = 'paid' THEN j.amount ELSE 0 END), 0) AS PaidAmount,
                   COALESCE(SUM(CASE WHEN j.paid_status = 'unpaid' AND j.is_free = 0 THEN j.amount ELSE 0 END), 0) AS DebtAmount
            FROM requesters r
            LEFT JOIN print_jobs j
                   ON j.requester_id = r.id
                  AND j.status NOT IN ('cancelled', 'error') {whereTime}
            WHERE r.active = 1
            GROUP BY r.id
            HAVING JobCount > 0 OR DebtAmount > 0
            ORDER BY TotalAmount DESC, r.name ASC;
            """;

        return conn.Query<RequesterReportRow>(sql).ToList();
    }

    public List<PrintJob> GetJobsForRequester(long requesterId, bool unpaidOnly = false, int limit = 500)
    {
        using var conn = _db.CreateConnection();
        string sql = "SELECT * FROM print_jobs WHERE requester_id = @requesterId AND status NOT IN ('cancelled', 'error')";
        if (unpaidOnly)
            sql += " AND paid_status = 'unpaid' AND is_free = 0";
        sql += " ORDER BY created_at DESC LIMIT @limit;";
        return conn.Query<PrintJob>(sql, new { requesterId, limit }).ToList();
    }
}

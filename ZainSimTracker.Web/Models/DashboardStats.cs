namespace ZainSimTracker.Web.Models;

public sealed class DashboardStats
{
    public int TotalSims { get; set; }
    public int ActiveSims { get; set; }
    public int InactiveSims { get; set; }
    public decimal MonthlyTotal { get; set; }
    public int RenewalsThisMonth { get; set; }
    public int AlertsThisMonth { get; set; }
}

namespace ZainSimTracker.Web.Models;

public sealed class AlertRow
{
    public string Msisdn { get; set; } = "";
    public string Month { get; set; } = "";
    public int RenewalCount { get; set; }
    public decimal TotalValue { get; set; }
}
